/** Downloads to the working directory (specs/office.md#downloads). */

import type { Stats } from "node:fs";
import { lstat, mkdir, open, realpath, rm, stat, type FileHandle } from "node:fs/promises";
import { dirname, join, relative, resolve, sep } from "node:path";

import {
  Cancelled,
  type FetchFunction,
  MAX_BODY_BYTES,
  OfficeError,
  REQUEST_TIMEOUT_MS,
  RequestFailure,
  USER_AGENT,
  isOk,
  statusFailure,
} from "./http.ts";
import { cleanLine, removeInvisible } from "./text.ts";

export const MAX_DOWNLOAD_BYTES = 268_435_456;

const NAME_CHARS = 200;
const UNSAFE = /[/\\:*?"<>|]/g;
const EDGES = /^[\p{White_Space}.]+|[\p{White_Space}.]+$/gu;
// Why: removeInvisible keeps tab and line feed; a download's name removes them too (specs/office.md#downloads).
const TAB_LF = /[\t\n]/g;
const DEVICE = /^(?:CON|PRN|AUX|NUL|COM[0-9]|LPT[0-9])$/i;

/** specs/office.md#downloads: the file name of a download. */
export function fileName(name: string): string {
  let safe = removeInvisible(name).replace(TAB_LF, "").replace(UNSAFE, "_").replace(EDGES, "");
  if (safe === "") return "download";
  if (safe.length > NAME_CHARS) {
    const code = safe.charCodeAt(NAME_CHARS - 1);
    const end = code >= 0xd800 && code <= 0xdbff ? NAME_CHARS - 1 : NAME_CHARS;
    safe = safe.slice(0, end);
  }
  const dot = safe.indexOf(".");
  const stem = dot === -1 ? safe : safe.slice(0, dot);
  return DEVICE.test(stem) ? `_${safe}` : safe;
}

export interface Target {
  readonly absolute: string;
  /** Relative to the working directory, `/`-separated. */
  readonly relative: string;
}

const OUTSIDE = "Office: saveTo must stay inside the working directory";

/** specs/office.md#downloads: a directory or the file could not be created or written. */
function cannotSave(relativeTarget: string, error: unknown): OfficeError {
  const reason = errorCode(error) ?? (error instanceof Error ? error.message : String(error));
  return new OfficeError(`Office: cannot save ${relativeTarget}: ${cleanLine(reason)}`);
}

function errorCode(error: unknown): string | undefined {
  if (typeof error !== "object" || error === null || !("code" in error)) return undefined;
  return typeof error.code === "string" ? error.code : undefined;
}

/** Absent paths: a missing component or a file where a directory was expected. */
function isAbsent(error: unknown): boolean {
  const code = errorCode(error);
  return code === "ENOENT" || code === "ENOTDIR";
}

/** Why: a case-sensitive string prefix, as `path.relative` ignores case on Windows. */
function isInside(path: string, root: string): boolean {
  return path === root || path.startsWith(root.endsWith(sep) ? root : root + sep);
}

/** The directory of the target, walked up to its nearest existing entry, must resolve inside `root`. */
async function checkNearestAncestor(directory: string, root: string): Promise<void> {
  let current = directory;
  for (;;) {
    try {
      await lstat(current);
    } catch (error) {
      if (!isAbsent(error)) throw error;
      const parent = dirname(current);
      if (parent === current) throw error;
      current = parent;
      continue;
    }
    // Why: a dangling symbolic link has no realpath; it must be refused, not walked past.
    let real: string;
    try {
      real = await realpath(current);
    } catch (error) {
      if (errorCode(error) === "ENOENT") throw new OfficeError(OUTSIDE);
      throw error;
    }
    if (!isInside(real, root)) throw new OfficeError(OUTSIDE);
    return;
  }
}

async function isExistingDirectory(path: string): Promise<boolean> {
  try {
    return (await stat(path)).isDirectory();
  } catch (error) {
    if (isAbsent(error)) return false;
    throw error;
  }
}

async function exists(path: string): Promise<boolean> {
  try {
    await lstat(path);
    return true;
  } catch (error) {
    if (isAbsent(error)) return false;
    throw error;
  }
}

/** specs/office.md#downloads: resolves the target, creates its missing directories, checks containment. */
export async function resolveTarget(
  cwd: string,
  saveTo: string | undefined,
  name: string,
): Promise<Target> {
  const base = resolve(cwd);
  const file = fileName(name);
  const path = saveTo?.replace(/\\/g, "/");
  // Why: join cannot fail on strings alone, so the reported target is known before any filesystem error.
  let relativeTarget = relative(base, join(base, path ?? file))
    .split(sep)
    .join("/");
  try {
    const target =
      path === undefined || path.endsWith("/") || (await isExistingDirectory(join(base, path)))
        ? join(base, path ?? "", file)
        : join(base, path);
    const directory = dirname(target);
    relativeTarget = relative(base, target).split(sep).join("/");
    const realBase = await realpath(base);
    await checkNearestAncestor(directory, realBase);
    await mkdir(directory, { recursive: true });
    if (!isInside(await realpath(directory), realBase)) throw new OfficeError(OUTSIDE);
    if (await exists(target)) {
      throw new OfficeError(`Office: ${relativeTarget} already exists; choose another saveTo`);
    }
    return { absolute: target, relative: relativeTarget };
  } catch (error) {
    if (error instanceof OfficeError) throw error;
    throw cannotSave(relativeTarget, error);
  }
}

export interface DownloadOptions {
  readonly fetch: FetchFunction;
  readonly url: string;
  readonly headers: Readonly<Record<string, string>>;
  readonly signal: AbortSignal | undefined;
  readonly target: Target;
  /** specs/office.md#requests: hides secrets in an error body before it is cut. */
  readonly redact?: (text: string) => string;
}

/** specs/office.md#downloads: the idle timeout and the byte limit, injectable for tests. */
export interface DownloadLimits {
  readonly idleMs?: number;
  readonly maxBytes?: number;
}

const TOO_LARGE = `file exceeds ${MAX_DOWNLOAD_BYTES} bytes`;
const TIMED_OUT = `timed out after ${REQUEST_TIMEOUT_MS / 1000} s`;

/** Whether the caller's signal has aborted (a fresh read defeats control-flow narrowing). */
function aborted(signal: AbortSignal | undefined): boolean {
  return signal?.aborted === true;
}

/** Creates the target exclusively, GETs the url, streams the body into it; returns the byte count. */
export async function saveDownload(
  options: DownloadOptions,
  limits: DownloadLimits = {},
): Promise<number> {
  const { signal, target } = options;
  if (aborted(signal)) throw new Cancelled();
  const idleMs = limits.idleMs ?? REQUEST_TIMEOUT_MS;
  const maxBytes = limits.maxBytes ?? MAX_DOWNLOAD_BYTES;

  const handle = await openExclusive(target);
  let owned: Owned;
  try {
    const before = await handle.stat();
    owned = { dev: before.dev, ino: before.ino };
  } catch (error) {
    await handle.close();
    await rm(target.absolute, { force: true });
    throw cannotSave(target.relative, error);
  }

  let failure: { readonly error: unknown } | undefined;
  let bytes = 0;
  try {
    bytes = await transfer(options, idleMs, maxBytes, handle);
  } catch (error) {
    failure = { error };
  }
  let closeError: unknown;
  try {
    await handle.close();
  } catch (error) {
    closeError = error;
  }
  // Why: the first failure is the one to report; the close error only decides a transfer that succeeded.
  if (failure === undefined) {
    if (closeError !== undefined) failure = { error: cannotSave(target.relative, closeError) };
    else if (aborted(signal)) failure = { error: new Cancelled() };
  }
  if (failure !== undefined) {
    await removeOwned(target, owned);
    throw failure.error;
  }
  return bytes;
}

/** The identity of the file this call created (specs/office.md#downloads). */
interface Owned {
  readonly dev: number;
  readonly ino: number;
}

async function openExclusive(target: Target): Promise<FileHandle> {
  try {
    return await open(target.absolute, "wx");
  } catch (error) {
    if (errorCode(error) === "EEXIST") {
      throw new OfficeError(`Office: ${target.relative} already exists; choose another saveTo`);
    }
    throw cannotSave(target.relative, error);
  }
}

/** specs/office.md#downloads: the file is removed only while the target still is the file this call created. */
async function removeOwned(target: Target, owned: Owned): Promise<void> {
  let info: Stats;
  try {
    info = await lstat(target.absolute);
  } catch (error) {
    if (isAbsent(error)) return;
    throw error;
  }
  if (info.dev !== owned.dev || info.ino !== owned.ino) return;
  await rm(target.absolute, { force: true });
}

async function transfer(
  options: DownloadOptions,
  idleMs: number,
  maxBytes: number,
  handle: FileHandle,
): Promise<number> {
  const { fetch, url, headers, signal } = options;
  const idle = new AbortController();
  let timer: ReturnType<typeof setTimeout> | undefined;
  const arm = (): void => {
    clearTimeout(timer);
    timer = setTimeout(() => idle.abort(), idleMs);
  };
  arm();
  const combined = signal === undefined ? idle.signal : AbortSignal.any([signal, idle.signal]);
  try {
    let response: Response;
    try {
      response = await fetch(url, {
        method: "GET",
        headers: { "User-Agent": USER_AGENT, ...headers },
        signal: combined,
      });
    } catch (error) {
      throw failureOf(error, signal, idle.signal);
    }
    return await readBody(response, handle, maxBytes, arm, signal, idle.signal, options);
  } finally {
    clearTimeout(timer);
  }
}

async function readBody(
  response: Response,
  handle: FileHandle,
  maxBytes: number,
  arm: () => void,
  signal: AbortSignal | undefined,
  idle: AbortSignal,
  { target, redact }: DownloadOptions,
): Promise<number> {
  try {
    if (!isOk(response.status)) {
      const bytes = await readUpTo(response, MAX_BODY_BYTES, arm);
      throw statusFailure({ status: response.status, headers: response.headers, bytes }, redact);
    }
    const declared = response.headers.get("content-length");
    if (declared !== null && Number(declared) > maxBytes) {
      await response.body?.cancel();
      throw new RequestFailure(TOO_LARGE);
    }
    if (response.body === null) return 0;
    const reader = response.body.getReader();
    let total = 0;
    for (;;) {
      const { done, value } = await reader.read();
      if (done) break;
      arm();
      total += value.byteLength;
      if (total > maxBytes) {
        await reader.cancel();
        throw new RequestFailure(TOO_LARGE);
      }
      try {
        await writeAll(handle, value);
      } catch (error) {
        await reader.cancel();
        throw cannotSave(target.relative, error);
      }
    }
    return total;
  } catch (error) {
    throw failureOf(error, signal, idle);
  }
}

async function writeAll(handle: FileHandle, chunk: Uint8Array): Promise<void> {
  let offset = 0;
  while (offset < chunk.byteLength) {
    const { bytesWritten } = await handle.write(chunk, offset, chunk.byteLength - offset);
    offset += bytesWritten;
  }
}

/** Reads the body up to `limit` bytes; the rest is not needed for the failure's reason. */
async function readUpTo(response: Response, limit: number, arm: () => void): Promise<Uint8Array> {
  if (response.body === null) return new Uint8Array();
  const reader = response.body.getReader();
  const chunks: Uint8Array[] = [];
  let total = 0;
  while (total < limit) {
    const { done, value } = await reader.read();
    if (done) break;
    arm();
    const kept = value.subarray(0, limit - total);
    chunks.push(kept);
    total += kept.byteLength;
  }
  await reader.cancel();
  return Buffer.concat(chunks);
}

/** Why: the caller's cancel and the idle timeout are both aborts; they must be told apart from network errors. */
function failureOf(error: unknown, signal: AbortSignal | undefined, idle: AbortSignal): Error {
  if (error instanceof RequestFailure || error instanceof OfficeError) return error;
  if (signal?.aborted === true) return new Cancelled();
  if (idle.aborted) return new RequestFailure(TIMED_OUT);
  return new RequestFailure(`network error: ${describe(error)}`);
}

function describe(error: unknown): string {
  if (!(error instanceof Error)) return String(error);
  const cause: unknown = error.cause;
  const detail = cause instanceof Error ? cause.message : undefined;
  return cleanLine(detail === undefined ? error.message : `${error.message} (${detail})`);
}

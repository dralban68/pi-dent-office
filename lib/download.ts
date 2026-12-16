/** Downloads to the working directory (specs/office.md#downloads). */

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

/** specs/office.md#downloads: the file name of a download. */
export function fileName(name: string): string {
  const safe = removeInvisible(name).replace(UNSAFE, "_").replace(EDGES, "");
  if (safe === "") return "download";
  if (safe.length <= NAME_CHARS) return safe;
  const code = safe.charCodeAt(NAME_CHARS - 1);
  const end = code >= 0xd800 && code <= 0xdbff ? NAME_CHARS - 1 : NAME_CHARS;
  return safe.slice(0, end);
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

function isInside(path: string, root: string): boolean {
  return path === root || path.startsWith(root + sep);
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
  let target: string;
  if (path === undefined) {
    target = join(base, file);
  } else if (path.endsWith("/") || (await isExistingDirectory(join(base, path)))) {
    target = join(base, path, file);
  } else {
    target = join(base, path);
  }
  const directory = dirname(target);
  const relativeTarget = relative(base, target).split(sep).join("/");

  const realBase = await realpath(base);
  await checkNearestAncestor(directory, realBase);
  try {
    await mkdir(directory, { recursive: true });
  } catch (error) {
    throw cannotSave(relativeTarget, error);
  }
  if (!isInside(await realpath(directory), realBase)) throw new OfficeError(OUTSIDE);

  if (await exists(target)) {
    throw new OfficeError(`Office: ${relativeTarget} already exists; choose another saveTo`);
  }
  return { absolute: target, relative: relativeTarget };
}

export interface DownloadOptions {
  readonly fetch: FetchFunction;
  readonly url: string;
  readonly headers: Readonly<Record<string, string>>;
  readonly signal: AbortSignal | undefined;
  readonly target: Target;
}

/** specs/office.md#downloads: the idle timeout and the byte limit, injectable for tests. */
export interface DownloadLimits {
  readonly idleMs?: number;
  readonly maxBytes?: number;
}

const TOO_LARGE = `file exceeds ${MAX_DOWNLOAD_BYTES} bytes`;
const TIMED_OUT = `timed out after ${REQUEST_TIMEOUT_MS / 1000} s`;

/** Creates the target exclusively, GETs the url, streams the body into it; returns the byte count. */
export async function saveDownload(
  options: DownloadOptions,
  limits: DownloadLimits = {},
): Promise<number> {
  const { signal, target } = options;
  if (signal?.aborted === true) throw new Cancelled();
  const idleMs = limits.idleMs ?? REQUEST_TIMEOUT_MS;
  const maxBytes = limits.maxBytes ?? MAX_DOWNLOAD_BYTES;

  let handle: FileHandle;
  try {
    handle = await open(target.absolute, "wx");
  } catch (error) {
    if (errorCode(error) === "EEXIST") {
      throw new OfficeError(`Office: ${target.relative} already exists; choose another saveTo`);
    }
    throw cannotSave(target.relative, error);
  }

  let done = false;
  try {
    const total = await transfer(options, idleMs, maxBytes, handle);
    done = true;
    return total;
  } finally {
    try {
      await handle.close();
    } finally {
      if (!done) await rm(target.absolute, { force: true });
    }
  }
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
    return await readBody(response, handle, maxBytes, arm, signal, idle.signal, options.target);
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
  target: Target,
): Promise<number> {
  try {
    if (!isOk(response.status)) {
      const bytes = await readUpTo(response, MAX_BODY_BYTES);
      throw statusFailure({ status: response.status, headers: response.headers, bytes });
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
async function readUpTo(response: Response, limit: number): Promise<Uint8Array> {
  if (response.body === null) return new Uint8Array();
  const reader = response.body.getReader();
  const chunks: Uint8Array[] = [];
  let total = 0;
  while (total < limit) {
    const { done, value } = await reader.read();
    if (done) break;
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

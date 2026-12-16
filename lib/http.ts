/** Requests and failures (specs/office.md#requests). */

import { readFileSync } from "node:fs";

import type { AccountKind } from "./config.ts";
import { cleanLine } from "./text.ts";

export const REQUEST_TIMEOUT_MS = 30_000;
export const MAX_BODY_BYTES = 4_194_304;
export const GRAPH_ROOT = "https://graph.microsoft.com/v1.0";
const MESSAGE_CHARS = 300;

export type FetchFunction = typeof globalThis.fetch;

/** A tool error whose message is the full `Office: …` text. */
export class OfficeError extends Error {
  constructor(message: string) {
    super(message);
    this.name = "OfficeError";
  }
}

export class Cancelled extends OfficeError {
  constructor() {
    super("Office: cancelled");
    this.name = "Cancelled";
  }
}

/** A request failure; the caller prefixes it with `Office: <service>.<action> failed: `. */
export class RequestFailure extends Error {
  readonly reason: string;
  /** Set for 401 and 403: the reason then takes the scopes hint of the call's account kind. */
  readonly scopesHint: boolean;
  constructor(reason: string, scopesHint = false) {
    super(reason);
    this.name = "RequestFailure";
    this.reason = reason;
    this.scopesHint = scopesHint;
  }

  /** The reason as the tool error shows it, for a call of account kind `kind`. */
  reasonFor(kind: AccountKind): string {
    return this.scopesHint
      ? `${this.reason} (check the account's permissions and the scopes of office.${kind})`
      : this.reason;
  }
}

/** A response that passed its byte cap. */
export class TooLarge extends RequestFailure {
  constructor(maxBytes: number) {
    super(`response exceeds ${maxBytes} bytes`);
    this.name = "TooLarge";
  }
}

export function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

function userAgent(): string {
  const pkg: unknown = JSON.parse(
    readFileSync(new URL("../package.json", import.meta.url), "utf8"),
  );
  const version = isRecord(pkg) && typeof pkg.version === "string" ? pkg.version : "0.0.0";
  return `pi-dent-office/${version}`;
}

export const USER_AGENT = userAgent();

export interface HttpRequest {
  readonly url: string;
  readonly method: "GET" | "POST" | "PATCH" | "PUT" | "DELETE";
  readonly headers?: Readonly<Record<string, string>>;
  readonly body?: string | Uint8Array<ArrayBuffer>;
}

export interface HttpResponse {
  readonly status: number;
  readonly headers: Headers;
  readonly bytes: Uint8Array;
}

/** Sends `request` under the 30 s limit and the call's signal; non-2xx statuses are returned. */
export async function send(
  fetch: FetchFunction,
  request: HttpRequest,
  signal: AbortSignal | undefined,
  maxBytes: number = MAX_BODY_BYTES,
): Promise<HttpResponse> {
  if (signal?.aborted === true) throw new Cancelled();
  const deadline = AbortSignal.timeout(REQUEST_TIMEOUT_MS);
  const combined = signal === undefined ? deadline : AbortSignal.any([signal, deadline]);
  try {
    const response = await fetch(request.url, {
      method: request.method,
      headers: { "User-Agent": USER_AGENT, ...request.headers },
      ...(request.body === undefined ? {} : { body: request.body }),
      signal: combined,
    });
    return {
      status: response.status,
      headers: response.headers,
      bytes: await readCapped(response, maxBytes),
    };
  } catch (error) {
    if (error instanceof RequestFailure || error instanceof Cancelled) throw error;
    if (isAborted(signal)) throw new Cancelled();
    if (deadline.aborted) {
      throw new RequestFailure(`timed out after ${REQUEST_TIMEOUT_MS / 1000} s`);
    }
    throw new RequestFailure(`network error: ${describe(error)}`);
  }
}

function isAborted(signal: AbortSignal | undefined): boolean {
  return signal?.aborted === true;
}

function describe(error: unknown): string {
  if (!(error instanceof Error)) return String(error);
  const cause: unknown = error.cause;
  const detail = cause instanceof Error ? cause.message : undefined;
  return cleanLine(detail === undefined ? error.message : `${error.message} (${detail})`);
}

async function readCapped(response: Response, maxBytes: number): Promise<Uint8Array> {
  if (response.body === null) return new Uint8Array();
  const reader = response.body.getReader();
  const chunks: Uint8Array[] = [];
  let total = 0;
  for (;;) {
    const { done, value } = await reader.read();
    if (done) break;
    total += value.byteLength;
    if (total > maxBytes) {
      await reader.cancel();
      throw new TooLarge(maxBytes);
    }
    chunks.push(value);
  }
  return Buffer.concat(chunks);
}

export function isOk(status: number): boolean {
  return status >= 200 && status <= 299;
}

export function textOf(response: HttpResponse): string {
  return new TextDecoder().decode(response.bytes);
}

/** The body as JSON, `{}` when empty, or a failure when it is not JSON. */
export function jsonOf(response: HttpResponse): unknown {
  const text = textOf(response);
  if (text.trim() === "") return {};
  try {
    return JSON.parse(text);
  } catch {
    // specs/office.md#requests: a body that is not JSON cannot be read; report it.
    throw new RequestFailure("unparsable response: the body is not JSON");
  }
}

function cut(text: string): string {
  return text.length > MESSAGE_CHARS ? `${text.slice(0, MESSAGE_CHARS)}…` : text;
}

/** specs/office.md#requests: the failure for a status outside 200–299. */
export function statusFailure(
  response: HttpResponse,
  redact: (text: string) => string = (text) => text,
): RequestFailure {
  let detail = "";
  try {
    const body: unknown = JSON.parse(textOf(response));
    const error = isRecord(body) ? body.error : undefined;
    if (isRecord(error) && typeof error.code === "string" && typeof error.message === "string") {
      detail = `: ${redact(cleanLine(error.code))}: ${cut(redact(cleanLine(error.message)))}`;
    }
  } catch {
    // A non-JSON error body has no detail; the status alone is the reason.
    detail = "";
  }
  let hint = "";
  const scopesHint = response.status === 401 || response.status === 403;
  if (!scopesHint && (response.status === 429 || response.status === 503)) {
    const after = response.headers.get("retry-after")?.trim() ?? "";
    if (/^\d+$/.test(after)) hint = ` (retry after ${after} s)`;
  }
  return new RequestFailure(`HTTP ${response.status}${detail}${hint}`, scopesHint);
}

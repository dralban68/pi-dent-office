/** The Graph client of one tool call (specs/office.md#requests) and the item shapes of specs/office.md#result. */

import {
  GRAPH_ROOT,
  RequestFailure,
  isOk,
  isRecord,
  jsonOf,
  send,
  statusFailure,
  type FetchFunction,
  type HttpResponse,
} from "./http.ts";
import { saveDownload, type Target } from "./download.ts";
import { cleanBody, cleanHtmlText, cleanLine } from "./text.ts";

/** An item as shown: ordered fields, the empty ones left out when rendered. */
export type Item = Readonly<Record<string, string>>;

export interface ActionOutput {
  readonly kind: "list" | "item" | "write";
  readonly items: readonly Item[];
  readonly more: boolean;
  /** The single item's text body; shown between the untrusted markers. */
  readonly body?: string;
  /** A trusted line shown after the item. */
  readonly note?: string;
}

export interface GraphRequest {
  readonly method: "GET" | "POST" | "PATCH" | "PUT" | "DELETE";
  readonly path: string;
  readonly query?: Readonly<Record<string, string>>;
  readonly headers?: Readonly<Record<string, string>>;
  readonly json?: unknown;
  readonly bytes?: Uint8Array<ArrayBuffer>;
}

export class Graph {
  readonly #fetch: FetchFunction;
  readonly #token: string;
  readonly #signal: AbortSignal | undefined;
  /** specs/office.md#requests: the access token and the download URLs of this call. */
  readonly #secrets: Set<string>;

  constructor(fetch: FetchFunction, token: string, signal: AbortSignal | undefined) {
    this.#fetch = fetch;
    this.#token = token;
    this.#signal = signal;
    this.#secrets = new Set([token]);
  }

  /** specs/office.md#requests: `text` with each secret of this call shown as `[redacted]`. */
  redact(text: string): string {
    let out = text;
    for (const secret of this.#secrets) {
      if (secret !== "") out = out.replaceAll(secret, "[redacted]");
    }
    return out;
  }

  /** Sends a Graph request; the JSON body of a 2xx answer, or a failure. */
  async call(request: GraphRequest): Promise<Record<string, unknown>> {
    const response = await this.raw(request);
    const body = jsonOf(response);
    return isRecord(body) ? body : {};
  }

  async raw(request: GraphRequest): Promise<HttpResponse> {
    const url = new URL(`${GRAPH_ROOT}${request.path}`);
    for (const [name, value] of Object.entries(request.query ?? {})) {
      url.searchParams.set(name, value);
    }
    const headers: Record<string, string> = {
      Authorization: `Bearer ${this.#token}`,
      Accept: "application/json",
      ...request.headers,
    };
    let body: string | Uint8Array<ArrayBuffer> | undefined;
    if (request.json !== undefined) {
      headers["Content-Type"] = "application/json";
      body = JSON.stringify(request.json);
    } else if (request.bytes !== undefined) {
      headers["Content-Type"] ??= "application/octet-stream";
      body = request.bytes;
    }
    const response = await send(
      this.#fetch,
      {
        url: url.toString(),
        method: request.method,
        headers,
        ...(body === undefined ? {} : { body }),
      },
      this.#signal,
    );
    if (!isOk(response.status)) throw statusFailure(response, (text) => this.redact(text));
    return response;
  }

  /** specs/office.md#downloads: streams a Graph path (`graphPath`) or an outside URL into `target`. */
  save(source: { readonly graphPath: string } | { readonly url: string }, target: Target) {
    const inGraph = "graphPath" in source;
    if (!inGraph) this.#secrets.add(source.url);
    return saveDownload({
      fetch: this.#fetch,
      url: inGraph ? `${GRAPH_ROOT}${source.graphPath}` : source.url,
      headers: inGraph ? { Authorization: `Bearer ${this.#token}` } : {},
      redact: (text) => this.redact(text),
      signal: this.#signal,
      target,
    });
  }

  /** A GET of a URL outside Graph, without the Authorization header. */
  async download(url: string, maxBytes: number): Promise<HttpResponse> {
    this.#secrets.add(url);
    const response = await send(this.#fetch, { url, method: "GET" }, this.#signal, maxBytes);
    if (!isOk(response.status)) throw statusFailure(response, (text) => this.redact(text));
    return response;
  }
}

/** `{x}` of specs/office.md#actions. */
export function seg(value: string): string {
  return encodeURIComponent(value);
}

/** A drive path, encoded segment by segment, without leading or trailing `/`. */
export function drivePath(path: string): string {
  return path
    .split("/")
    .filter((part) => part !== "")
    .map((part) => encodeURIComponent(part))
    .join("/");
}

/** The `value` array of a Graph collection, and whether a next page exists. */
export function collection(body: Record<string, unknown>): {
  readonly values: readonly Record<string, unknown>[];
  readonly more: boolean;
} {
  const value = Array.isArray(body.value) ? body.value : [];
  return {
    values: value.filter((item) => isRecord(item)),
    more: typeof body["@odata.nextLink"] === "string",
  };
}

/** The value at a dotted path, as cleaned single-line text (HTML only if `html`), or `""`. */
export function field(source: unknown, path: string, html = false): string {
  let node: unknown = source;
  for (const key of path.split(".")) {
    if (!isRecord(node)) return "";
    node = node[key];
  }
  if (typeof node === "string") return html ? cleanHtmlText(node) : cleanLine(node);
  if (typeof node === "number" || typeof node === "boolean") return String(node);
  return "";
}

/** `Name <address>` of an `emailAddress`-bearing recipient. */
export function person(source: unknown): string {
  const name = field(source, "emailAddress.name");
  const address = field(source, "emailAddress.address");
  if (name !== "" && address !== "" && name !== address) return `${name} <${address}>`;
  return address === "" ? name : address;
}

export function people(source: unknown): string {
  return Array.isArray(source)
    ? source
        .map((item) => person(item))
        .filter(Boolean)
        .join(", ")
    : "";
}

export function bodyText(source: unknown): string {
  const content = isRecord(source) ? source.content : undefined;
  if (typeof content !== "string") return "";
  const html = isRecord(source) && source.contentType === "html";
  return cleanBody(content, html);
}

export function recipients(addresses: readonly string[]): { emailAddress: { address: string } }[] {
  return addresses.map((address) => ({ emailAddress: { address } }));
}

export function writeOutput(body: Record<string, unknown>): ActionOutput {
  const item: Record<string, string> = {};
  const id = field(body, "id");
  const link = field(body, "webUrl") || field(body, "webLink");
  if (id !== "") item.id = id;
  if (link !== "") item.link = link;
  return { kind: "write", items: Object.keys(item).length > 0 ? [item] : [], more: false };
}

export { RequestFailure };

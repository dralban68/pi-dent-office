/** Shared fixtures: a fake `fetch` and a signed-in store for the test seam (specs/office.md#test-seam). */

import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";

import { resolveConfig, type OfficeConfig } from "../lib/config.ts";
import { createOffice } from "../lib/office.ts";
import { storePath, writeStore, type Account } from "../lib/store.ts";
import type { CallContext } from "../lib/tool.ts";
import type { OfficeParams } from "../lib/params.ts";

export interface Recorded {
  readonly url: string;
  readonly method: string;
  readonly headers: Record<string, string>;
  readonly body: string;
}

export type Reply = (request: Recorded) => Response | Promise<Response>;

/** A fetch that records each request and answers by the first route whose `METHOD url-prefix` matches. */
export function fakeFetch(routes: Record<string, Reply>) {
  const requests: Recorded[] = [];
  const fetch = async (input: string | URL | Request, init: RequestInit = {}) => {
    const url = String(input);
    const headers: Record<string, string> = {};
    for (const [name, value] of new Headers(init.headers).entries()) headers[name] = value;
    const body =
      typeof init.body === "string"
        ? init.body
        : init.body instanceof Uint8Array
          ? new TextDecoder().decode(init.body)
          : "";
    const request: Recorded = { url, method: init.method ?? "GET", headers, body };
    requests.push(request);
    init.signal?.throwIfAborted();
    const key = Object.keys(routes).find((route) => {
      const [method, prefix] = route.split(" ");
      return method === request.method && url.startsWith(prefix ?? "");
    });
    const reply = key === undefined ? undefined : routes[key];
    if (reply === undefined)
      throw new TypeError(`fetch failed (no route for ${request.method} ${url})`);
    return reply(request);
  };
  return { fetch: fetch as typeof globalThis.fetch, requests };
}

export function json(body: unknown, status = 200, headers: Record<string, string> = {}): Response {
  return new Response(JSON.stringify(body), {
    status,
    headers: { "content-type": "application/json", ...headers },
  });
}

export const NOW = Date.parse("2026-05-04T08:00:00.000Z");
export const GRAPH = "https://graph.microsoft.com/v1.0";
export const LOGIN = "https://login.microsoftonline.com/organizations/oauth2/v2.0";
export const NONCE = "0123456789ab";
export const CONFIG: OfficeConfig = resolveConfig({});

export function tempHome(t: { after: (fn: () => void) => void }): string {
  const home = mkdtempSync(join(tmpdir(), "pi-dent-office-test-"));
  t.after(() => rmSync(home, { recursive: true, force: true }));
  return home;
}

export function account(overrides: Partial<Account> = {}): Account {
  return {
    clientId: CONFIG.work.clientId,
    tenant: CONFIG.work.tenant,
    username: "ada@example.com",
    accessToken: "access-1",
    refreshToken: "refresh-1",
    expiresAt: NOW + 3_600_000,
    ...overrides,
  };
}

/** The pi-dent directory of `home` when PI_DENT_DIR is unset (specs/office.md#test-seam). */
export function piDentDirOf(home: string): string {
  return join(home, ".pi", "pi-dent");
}

export function signIn(home: string, overrides: Partial<Account> = {}): void {
  writeStore(storePath(piDentDirOf(home)), [account(overrides)]);
}

export interface Notice {
  readonly message: string;
  readonly level: string;
}

export function context(hasUI = false, cwd = process.cwd()) {
  const notices: Notice[] = [];
  const updates: string[] = [];
  const ctx: CallContext = {
    hasUI,
    cwd,
    notify: (message, level) => notices.push({ message, level }),
    update: (text) => updates.push(text),
  };
  return { ctx, notices, updates };
}

/** An office instance on a temporary home with a fake fetch; `sleep` resolves at once. */
export function office(home: string, routes: Record<string, Reply>, config: OfficeConfig = CONFIG) {
  const fake = fakeFetch(routes);
  let clock = NOW;
  const instance = createOffice({
    fetch: fake.fetch,
    now: () => clock,
    sleep: async (ms, signal) => {
      signal.throwIfAborted();
      clock += ms;
      await new Promise((resolve) => setImmediate(resolve));
    },
    homeDir: home,
    env: {},
    config,
    nonce: () => NONCE,
  });
  return { ...instance, requests: fake.requests };
}

/** Calls the tool's execute with a context of `hasUI`, working directory `cwd`. */
export async function call(
  instance: ReturnType<typeof office>,
  params: OfficeParams,
  hasUI = false,
  signal?: AbortSignal,
  confirm?: (title: string, message: string) => Promise<boolean>,
  cwd = process.cwd(),
) {
  const notices: Notice[] = [];
  const updates: string[] = [];
  const result = await instance.tool.execute(
    "call-1",
    params as never,
    signal,
    (partial) => updates.push(textOf(partial)),
    {
      hasUI,
      cwd,
      ui: {
        notify: (message: string, level: string) => notices.push({ message, level }),
        confirm: confirm ?? (async () => false),
      },
    } as never,
  );
  return { result, text: textOf(result), notices, updates };
}

/** Calls with a UI; resolves with the error the call ended with, its notices and partial updates. */
export async function callWithUI(
  instance: ReturnType<typeof office>,
  params: OfficeParams,
  signal?: AbortSignal,
) {
  const notices: Notice[] = [];
  const updates: string[] = [];
  const error = await instance.tool
    .execute("call-1", params as never, signal, (partial) => updates.push(textOf(partial)), {
      hasUI: true,
      cwd: process.cwd(),
      ui: {
        notify: (message: string, level: string) => notices.push({ message, level }),
        confirm: async () => false,
      },
    } as never)
    .then(
      () => "",
      (e: Error) => e.message,
    );
  return { error, notices, updates };
}

/** Lets background work run until `check` holds; throws when it never does. */
export async function until(check: () => boolean): Promise<void> {
  for (let i = 0; i < 200; i++) {
    if (check()) return;
    await new Promise((resolve) => setImmediate(resolve));
  }
  throw new Error("the condition was not reached");
}

export function textOf(result: { content: { type: string; text?: string }[] }): string {
  return result.content.map((part) => part.text ?? "").join("\n");
}

/** A base64url JWT whose payload holds `claims`. */
export function idToken(claims: Record<string, unknown>): string {
  const part = (value: unknown) => Buffer.from(JSON.stringify(value)).toString("base64url");
  return `${part({ alg: "none" })}.${part(claims)}.sig`;
}

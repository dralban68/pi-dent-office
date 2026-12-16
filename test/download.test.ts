import assert from "node:assert/strict";
import {
  existsSync,
  mkdirSync,
  mkdtempSync,
  readFileSync,
  renameSync,
  rmSync,
  symlinkSync,
  writeFileSync,
} from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import test from "node:test";

import {
  Cancelled,
  OfficeError,
  RequestFailure,
  type FetchFunction,
  USER_AGENT,
} from "../lib/http.ts";
import { MAX_DOWNLOAD_BYTES, fileName, resolveTarget, saveDownload } from "../lib/download.ts";

function tempDir(t: { after: (fn: () => void) => void }): string {
  const dir = mkdtempSync(join(tmpdir(), "pi-dent-download-"));
  t.after(() => rmSync(dir, { recursive: true, force: true }));
  return dir;
}

/** A body that sends nothing and errors when the request's signal aborts, as fetch does. */
function silentBody(signal: AbortSignal | null | undefined): ReadableStream<Uint8Array> {
  return new ReadableStream<Uint8Array>({
    start(controller) {
      signal?.addEventListener("abort", () => controller.error(signal.reason));
    },
  });
}

function fakeFetch(reply: (init: RequestInit) => Response): {
  fetch: FetchFunction;
  calls: { url: string; init: RequestInit | undefined }[];
} {
  const calls: { url: string; init: RequestInit | undefined }[] = [];
  const fetch = (async (input: string | URL | Request, init?: RequestInit) => {
    calls.push({ url: String(input), init });
    return reply(init ?? {});
  }) as FetchFunction;
  return { fetch, calls };
}

test("fileName removes separators, controls and invisible characters", () => {
  assert.equal(fileName('a/b\\c:d*e?f"g<h>i|j'), "a_b_c_d_e_f_g_h_i_j");
  assert.equal(fileName("a\u0001b\u200Bc\uFE0Fd"), "abcd");
  assert.equal(fileName("a\tb\nc\rd"), "abcd");
});

test("fileName prefixes a Windows device name with an underscore", () => {
  assert.equal(fileName("nul.txt"), "_nul.txt");
  assert.equal(fileName("Com1"), "_Com1");
  assert.equal(fileName("CON"), "_CON");
  assert.equal(fileName("lpt9.log"), "_lpt9.log");
  assert.equal(fileName("COM0"), "_COM0");
  assert.equal(fileName("aux"), "_aux");
  assert.equal(fileName("console.txt"), "console.txt");
  assert.equal(fileName("com10"), "com10");
  assert.equal(fileName("null.txt"), "null.txt");
});

test("fileName strips white space and dots from both ends", () => {
  assert.equal(fileName(" ..a. "), "a");
  assert.equal(fileName("  a b  "), "a b");
  assert.equal(fileName(".hidden"), "hidden");
});

test("fileName is download when nothing is left", () => {
  assert.equal(fileName(""), "download");
  assert.equal(fileName("..."), "download");
  assert.equal(fileName(" \u200B "), "download");
});

test("fileName cuts at 200 UTF-16 code units", () => {
  assert.equal(fileName("x".repeat(250)).length, 200);
  assert.equal(fileName("a".repeat(200) + "b"), "a".repeat(200));
});

test("fileName does not split a surrogate pair at the cut", () => {
  const cut = fileName("a".repeat(199) + "\u{1F600}");
  assert.equal(cut, "a".repeat(199));
  assert.equal(cut.length, 199);
});

test("resolveTarget without saveTo is the file name in the working directory", async (t) => {
  const cwd = tempDir(t);
  const target = await resolveTarget(cwd, undefined, "a.pdf");
  assert.equal(target.absolute, join(cwd, "a.pdf"));
  assert.equal(target.relative, "a.pdf");
});

test("resolveTarget with a trailing slash puts the file in a created directory", async (t) => {
  const cwd = tempDir(t);
  const target = await resolveTarget(cwd, "out/", "a.pdf");
  assert.equal(target.relative, "out/a.pdf");
  assert.ok(existsSync(join(cwd, "out")));
});

test("resolveTarget with an existing directory puts the file in it", async (t) => {
  const cwd = tempDir(t);
  mkdirSync(join(cwd, "docs"));
  const target = await resolveTarget(cwd, "docs", "a.pdf");
  assert.equal(target.relative, "docs/a.pdf");
});

test("resolveTarget creates missing directories of a nested file", async (t) => {
  const cwd = tempDir(t);
  const target = await resolveTarget(cwd, "x/y/z.txt", "ignored");
  assert.equal(target.absolute, join(cwd, "x", "y", "z.txt"));
  assert.ok(existsSync(join(cwd, "x", "y")));
});

test("resolveTarget accepts a working-directory child named ..foo", async (t) => {
  const cwd = tempDir(t);
  mkdirSync(join(cwd, "..foo"));
  const target = await resolveTarget(cwd, "..foo/", "a.txt");
  assert.equal(target.absolute, join(cwd, "..foo", "a.txt"));
  assert.equal(target.relative, "..foo/a.txt");
});

test("resolveTarget turns a NUL byte in the path into a cannot save error", async (t) => {
  const cwd = tempDir(t);
  await assert.rejects(
    resolveTarget(cwd, "bad\u0000name.txt", "f"),
    (error: unknown) =>
      error instanceof OfficeError && error.message.startsWith("Office: cannot save bad"),
  );
});

test("resolveTarget turns an over-long name into a cannot save error", async (t) => {
  const cwd = tempDir(t);
  // Why: a name longer than the filesystem's single-component limit; the bytes exceed 255 here.
  const saveTo = "é".repeat(256);
  await assert.rejects(resolveTarget(cwd, saveTo, "f.txt"), {
    message: `Office: cannot save ${saveTo}: ENAMETOOLONG`,
  });
});

test("resolveTarget reads a backslash as a separator", async (t) => {
  const cwd = tempDir(t);
  const target = await resolveTarget(cwd, "x\\y.txt", "ignored");
  assert.equal(target.relative, "x/y.txt");
});

test("resolveTarget refuses a symbolic directory pointing outside and creates nothing outside", async (t) => {
  const cwd = tempDir(t);
  const outside = tempDir(t);
  symlinkSync(outside, join(cwd, "link"));
  await assert.rejects(resolveTarget(cwd, "link/sub/f.txt", "f"), {
    name: "OfficeError",
    message: "Office: saveTo must stay inside the working directory",
  });
  assert.equal(existsSync(join(outside, "sub")), false);
});

test("resolveTarget refuses a dangling symbolic directory", async (t) => {
  const cwd = tempDir(t);
  const outside = tempDir(t);
  symlinkSync(join(outside, "nowhere"), join(cwd, "dangle"));
  await assert.rejects(resolveTarget(cwd, "dangle/f.txt", "f"), {
    message: "Office: saveTo must stay inside the working directory",
  });
  assert.equal(existsSync(join(outside, "nowhere")), false);
});

test("resolveTarget refuses an existing file", async (t) => {
  const cwd = tempDir(t);
  writeFileSync(join(cwd, "keep.txt"), "old");
  await assert.rejects(resolveTarget(cwd, "keep.txt", "f"), OfficeError);
  await assert.rejects(resolveTarget(cwd, "keep.txt", "f"), {
    message: "Office: keep.txt already exists; choose another saveTo",
  });
});

test("resolveTarget refuses a dangling symbolic link at the target", async (t) => {
  const cwd = tempDir(t);
  const outside = tempDir(t);
  symlinkSync(join(outside, "made"), join(cwd, "dangle"));
  await assert.rejects(resolveTarget(cwd, "dangle", "f"), {
    message: "Office: dangle already exists; choose another saveTo",
  });
  assert.equal(existsSync(join(outside, "made")), false);
});

test("saveDownload writes the bytes, sends the headers and returns the count", async (t) => {
  const cwd = tempDir(t);
  const target = await resolveTarget(cwd, undefined, "a.txt");
  const { fetch, calls } = fakeFetch(() => new Response("hello world"));
  const bytes = await saveDownload({
    fetch,
    url: "https://graph.example/file",
    headers: { Authorization: "Bearer t" },
    signal: undefined,
    target,
  });
  assert.equal(bytes, 11);
  assert.equal(readFileSync(target.absolute, "utf8"), "hello world");
  assert.equal(calls.length, 1);
  assert.equal(calls[0]?.url, "https://graph.example/file");
  assert.equal(calls[0]?.init?.method, "GET");
  assert.deepEqual(calls[0]?.init?.headers, {
    "User-Agent": USER_AGENT,
    Authorization: "Bearer t",
  });
});

test("saveDownload streams chunks into the file", async (t) => {
  const cwd = tempDir(t);
  const target = await resolveTarget(cwd, undefined, "a.txt");
  const { fetch } = fakeFetch(
    () =>
      new Response(
        new ReadableStream<Uint8Array>({
          start(controller) {
            controller.enqueue(new TextEncoder().encode("abc"));
            controller.enqueue(new TextEncoder().encode("defg"));
            controller.close();
          },
        }),
      ),
  );
  const bytes = await saveDownload({
    fetch,
    url: "https://x",
    headers: {},
    signal: undefined,
    target,
  });
  assert.equal(bytes, 7);
  assert.equal(readFileSync(target.absolute, "utf8"), "abcdefg");
});

test("saveDownload on a non-2xx status fails with the status and removes the file", async (t) => {
  const cwd = tempDir(t);
  const target = await resolveTarget(cwd, undefined, "a.txt");
  const { fetch } = fakeFetch(
    () => new Response('{"error":{"code":"NotFound","message":"gone"}}', { status: 404 }),
  );
  await assert.rejects(
    saveDownload({ fetch, url: "https://x", headers: {}, signal: undefined, target }),
    (error: unknown) => error instanceof RequestFailure && error.message.startsWith("HTTP 404"),
  );
  assert.equal(existsSync(target.absolute), false);
});

test("saveDownload abandons a body over the limit and removes the file", async (t) => {
  const cwd = tempDir(t);
  const target = await resolveTarget(cwd, undefined, "a.txt");
  const { fetch } = fakeFetch(
    () =>
      new Response(
        new ReadableStream<Uint8Array>({
          start(controller) {
            controller.enqueue(new TextEncoder().encode("123456"));
            controller.enqueue(new TextEncoder().encode("789012"));
            controller.close();
          },
        }),
      ),
  );
  await assert.rejects(
    saveDownload(
      { fetch, url: "https://x", headers: {}, signal: undefined, target },
      { maxBytes: 10 },
    ),
    { name: "RequestFailure", message: `file exceeds ${MAX_DOWNLOAD_BYTES} bytes` },
  );
  assert.equal(existsSync(target.absolute), false);
});

test("saveDownload refuses a declared content-length over the limit before reading", async (t) => {
  const cwd = tempDir(t);
  const target = await resolveTarget(cwd, undefined, "a.txt");
  const { fetch } = fakeFetch(() => new Response("abc", { headers: { "content-length": "100" } }));
  await assert.rejects(
    saveDownload(
      { fetch, url: "https://x", headers: {}, signal: undefined, target },
      { maxBytes: 10 },
    ),
    { name: "RequestFailure", message: `file exceeds ${MAX_DOWNLOAD_BYTES} bytes` },
  );
  assert.equal(existsSync(target.absolute), false);
});

test("saveDownload cancelled by the caller throws Cancelled and removes the file", async (t) => {
  const cwd = tempDir(t);
  const target = await resolveTarget(cwd, undefined, "a.txt");
  const controller = new AbortController();
  const { fetch } = fakeFetch((init) => new Response(silentBody(init.signal)));
  const pending = saveDownload(
    { fetch, url: "https://x", headers: {}, signal: controller.signal, target },
    { idleMs: 10_000 },
  );
  setTimeout(() => controller.abort(), 10);
  await assert.rejects(pending, Cancelled);
  assert.equal(existsSync(target.absolute), false);
});

test("saveDownload keeps a replacement file when the target is swapped mid-stream", async (t) => {
  const cwd = tempDir(t);
  const target = await resolveTarget(cwd, undefined, "a.txt");
  const { fetch } = fakeFetch(
    () =>
      new Response(
        new ReadableStream<Uint8Array>({
          start(stream) {
            stream.enqueue(new TextEncoder().encode("abc"));
            setTimeout(() => {
              renameSync(target.absolute, join(cwd, "moved.txt"));
              writeFileSync(target.absolute, "replacement");
              stream.error(new Error("swapped"));
            }, 0);
          },
        }),
      ),
  );
  await assert.rejects(
    saveDownload({ fetch, url: "https://x", headers: {}, signal: undefined, target }),
    (error: unknown) => error instanceof RequestFailure && error.message.includes("swapped"),
  );
  assert.equal(readFileSync(join(cwd, "moved.txt"), "utf8"), "abc");
  assert.equal(readFileSync(target.absolute, "utf8"), "replacement");
});

test("saveDownload throws Cancelled when the caller aborts after the body was fully read", async (t) => {
  const cwd = tempDir(t);
  const target = await resolveTarget(cwd, undefined, "a.txt");
  const controller = new AbortController();
  const { fetch } = fakeFetch(
    () =>
      new Response(
        new ReadableStream<Uint8Array>({
          start(stream) {
            stream.enqueue(new TextEncoder().encode("abc"));
            controller.abort();
            stream.close();
          },
        }),
      ),
  );
  await assert.rejects(
    saveDownload({ fetch, url: "https://x", headers: {}, signal: controller.signal, target }),
    Cancelled,
  );
  assert.equal(existsSync(target.absolute), false);
});

test("saveDownload's failure body reader stays alive while chunks keep arriving", async (t) => {
  const cwd = tempDir(t);
  const target = await resolveTarget(cwd, undefined, "a.txt");
  let interval: ReturnType<typeof setInterval> | undefined;
  const { fetch } = fakeFetch(
    () =>
      new Response(
        new ReadableStream<Uint8Array>({
          start(stream) {
            let sent = 0;
            interval = setInterval(() => {
              sent += 10;
              stream.enqueue(new TextEncoder().encode("x".repeat(10)));
              if (sent >= 60) {
                clearInterval(interval);
                stream.close();
              }
            }, 30);
          },
          cancel() {
            if (interval !== undefined) clearInterval(interval);
          },
        }),
        { status: 404 },
      ),
  );
  await assert.rejects(
    saveDownload(
      { fetch, url: "https://x", headers: {}, signal: undefined, target },
      { idleMs: 50 },
    ),
    (error: unknown) => error instanceof RequestFailure && error.message.startsWith("HTTP 404"),
  );
  assert.equal(existsSync(target.absolute), false);
});

test("saveDownload with no bytes for the idle time times out and removes the file", async (t) => {
  const cwd = tempDir(t);
  const target = await resolveTarget(cwd, undefined, "a.txt");
  const { fetch } = fakeFetch((init) => new Response(silentBody(init.signal)));
  await assert.rejects(
    saveDownload(
      { fetch, url: "https://x", headers: {}, signal: undefined, target },
      { idleMs: 20 },
    ),
    { name: "RequestFailure", message: "timed out after 30 s" },
  );
  assert.equal(existsSync(target.absolute), false);
});

test("saveDownload refuses an existing target and leaves it untouched", async (t) => {
  // Why: a file created between resolveTarget and saveDownload is refused by the exclusive open.
  const cwd = tempDir(t);
  writeFileSync(join(cwd, "a.txt"), "old");
  // Why: resolveTarget refuses an existing file, so the target is built by hand to reach saveDownload.
  const target = { absolute: join(cwd, "a.txt"), relative: "a.txt" };
  const { fetch, calls } = fakeFetch(() => new Response("new"));
  await assert.rejects(
    saveDownload({ fetch, url: "https://x", headers: {}, signal: undefined, target }),
    {
      name: "OfficeError",
      message: "Office: a.txt already exists; choose another saveTo",
    },
  );
  assert.equal(calls.length, 0);
  assert.equal(readFileSync(join(cwd, "a.txt"), "utf8"), "old");
});

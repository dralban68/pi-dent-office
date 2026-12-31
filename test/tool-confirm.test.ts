import assert from "node:assert/strict";
import { test } from "node:test";

import { resolveConfig } from "../lib/config.ts";
import { cleanBody } from "../lib/text.ts";
import { GRAPH, call, json, office, signIn, tempHome, textOf } from "./helpers.ts";

const CONFIRM = resolveConfig({
  project: { path: "/p", root: { office: { confirmWrites: true } } },
});

function reply(t: { after: (fn: () => void) => void }, body: string) {
  const home = tempHome(t);
  signIn(home);
  const o = office(
    home,
    { [`POST ${GRAPH}/me/messages/m1/reply`]: () => new Response(null, { status: 202 }) },
    CONFIRM,
  );
  return {
    o,
    params: { service: "outlook", action: "reply_message", id: "m1", body, replyAll: true },
  };
}

test("dialog values are one line: line feeds shown, invisible characters removed", async (t) => {
  const { o, params } = reply(t, "ok\nreplyAll: false\u200b\u0007");
  let message = "";
  await call(o, params as never, true, undefined, async (_title, m) => {
    message = m;
    return true;
  });
  assert.equal(
    message,
    "outlook.reply_message (work account)\nid: m1\nbody: ok⏎replyAll: false\nreplyAll: true",
  );
});

/** specs/office.md#write-confirmation */
test("the draft actions ask first, showing their used parameters", async (t) => {
  const o = office(tempHome(t), {}, CONFIRM);
  const cases = [
    [
      { action: "create_draft", to: ["a@b.c"], subject: "s", body: "b", replyAll: true },
      "outlook.create_draft (work account)\nto: a@b.c\nsubject: s\nbody: b",
    ],
    [
      { action: "create_reply_draft", id: "m1", body: "b", replyAll: true },
      "outlook.create_reply_draft (work account)\nid: m1\nbody: b\nreplyAll: true",
    ],
    [{ action: "send_draft", id: "d1" }, "outlook.send_draft (work account)\nid: d1"],
  ] as const;
  for (const [params, expected] of cases) {
    let message = "";
    await assert.rejects(
      call(o, { service: "outlook", ...params } as never, true, undefined, async (_title, m) => {
        message = m;
        return false;
      }),
      { message: `Office: outlook.${params.action} was not confirmed by the user` },
    );
    assert.equal(message, expected);
  }
  assert.equal(o.requests.length, 0);
});

test("dialog values cut at 200 units without splitting a surrogate pair", async (t) => {
  const { o, params } = reply(t, `${"a".repeat(199)}😀tail`);
  let message = "";
  await call(o, params as never, true, undefined, async (_title, m) => {
    message = m;
    return true;
  });
  assert.ok(message.includes(`body: ${"a".repeat(199)}…\n`));
});

test("the dialog gets the call's signal; an abort during it cancels before sign-in", async (t) => {
  const home = tempHome(t);
  const o = office(home, {}, CONFIRM);
  const controller = new AbortController();
  const params = {
    service: "outlook",
    action: "send_message",
    to: ["a@b.c"],
    subject: "s",
    body: "b",
  };
  let received: AbortSignal | undefined;
  const ui = {
    notify: () => undefined,
    confirm: async (_t: string, _m: string, options?: { signal?: AbortSignal }) => {
      received = options?.signal;
      controller.abort();
      return true;
    },
  };
  await assert.rejects(
    o.tool.execute("c", params as never, controller.signal, undefined, {
      hasUI: true,
      ui,
    } as never),
    { message: "Office: cancelled" },
  );
  assert.equal(received, controller.signal);
  assert.equal(o.requests.length, 0);
});

test("the partial result names the account kind of the call", async (t) => {
  const login = "https://login.microsoftonline.com/consumers/oauth2/v2.0";
  const o = office(tempHome(t), {
    [`POST ${login}/devicecode`]: () =>
      json({
        device_code: "d",
        user_code: "AB",
        verification_uri: "https://v",
        expires_in: 900,
        interval: 5,
      }),
    [`POST ${login}/token`]: () =>
      json({ access_token: "a", refresh_token: "r", expires_in: 3600 }),
    [`GET ${GRAPH}/me/mailFolders/inbox/messages`]: () => json({ value: [] }),
  });
  const kinds: unknown[] = [];
  await assert.rejects(
    o.tool.execute(
      "c",
      { service: "outlook", action: "list_messages", account: "personal" } as never,
      undefined,
      (partial) => kinds.push(partial.details?.account),
      { hasUI: true, ui: { notify: () => undefined } } as never,
    ),
    (e: Error) => e.message.endsWith(" Then call Office again."),
  );
  assert.deepEqual(kinds, ["personal"]);
});

test("a real random nonce: 12 hex digits, same in both markers", async (t) => {
  const home = tempHome(t);
  signIn(home);
  const { createOffice } = await import("../lib/office.ts");
  const fake = (await import("./helpers.ts")).fakeFetch({
    [`GET ${GRAPH}/me/messages/m1`]: () =>
      json({ id: "m1", subject: "s", body: { contentType: "text", content: "hi" } }),
  });
  const instance = createOffice({
    fetch: fake.fetch,
    now: () => Date.parse("2026-05-04T08:00:00.000Z"),
    sleep: async () => undefined,
    homeDir: home,
    env: {},
    config: resolveConfig({}),
  });
  const result = await instance.tool.execute(
    "c",
    { service: "outlook", action: "get_message", id: "m1" } as never,
    undefined,
    undefined,
    { hasUI: false, ui: { notify: () => undefined } } as never,
  );
  const text = textOf(result);
  const open = /^<<<untrusted ([0-9a-f]{12})$/m.exec(text);
  assert.ok(open, text);
  assert.ok(text.includes(`\n>>>untrusted ${open[1]}`));
});

test("<br> with attributes is a line break", () => {
  assert.equal(cleanBody('a<br class="x">b<BR id=1 />c', true), "a\nb\nc");
});

test("read_file without a webUrl ends in `Not shown: <reason>.`", async (t) => {
  const home = tempHome(t);
  signIn(home);
  const o = office(home, {
    [`GET ${GRAPH}/drives/d1/items/i1`]: () => json({ id: "i1", name: "b.bin", size: 3 }),
  });
  const { text } = await call(o, {
    service: "sharepoint",
    action: "read_file",
    driveId: "d1",
    id: "i1",
  } as never);
  assert.ok(text.endsWith("\n\nNot shown: not a text file."), text);
});

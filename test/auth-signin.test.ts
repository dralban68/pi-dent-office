import assert from "node:assert/strict";
import { mkdirSync, writeFileSync } from "node:fs";
import { dirname } from "node:path";
import { test } from "node:test";

import { Auth, type Prompter } from "../lib/auth.ts";
import { storePath } from "../lib/store.ts";
import {
  CONFIG,
  GRAPH,
  LOGIN,
  NOW,
  call,
  fakeFetch,
  json,
  office,
  signIn,
  tempHome,
  type Notice,
  type Reply,
} from "./helpers.ts";

/** specs/office.md#device-sign-in and #sign-in-errors */

const params = { service: "teams", action: "list_teams" };
const me: Record<string, Reply> = {
  [`GET ${GRAPH}/me/joinedTeams`]: () => json({ value: [] }),
};
const code = (extra: Record<string, unknown> = {}) =>
  json({
    device_code: "dev-1",
    user_code: "ABCD-1234",
    verification_uri: "https://microsoft.com/devicelogin",
    expires_in: 900,
    interval: 5,
    ...extra,
  });
const pending = () => json({ error: "authorization_pending" }, 400);
const tokens = () => json({ access_token: "a", refresh_token: "r", expires_in: 3600 });
const later = () => new Promise((resolve) => setImmediate(resolve));
const settle = async () => {
  for (let i = 0; i < 20; i++) await later();
};

test("concurrent calls on first use share one device sign-in", async (t) => {
  const home = tempHome(t);
  let codes = 0;
  const answers = [pending(), tokens()];
  const o = office(home, {
    [`POST ${LOGIN}/devicecode`]: async () => {
      codes += 1;
      await later();
      return code();
    },
    [`POST ${LOGIN}/token`]: () => answers.shift() ?? tokens(),
    ...me,
  });
  const [a, b] = await Promise.all([call(o, params, true), call(o, params, true)]);
  assert.equal(codes, 1);
  assert.match(a.text, /No items/);
  assert.match(b.text, /No items/);
  assert.equal(a.notices.length, 1);
  assert.equal(b.notices.length, 1);
});

test("concurrent refreshes of one account share one request", async (t) => {
  const home = tempHome(t);
  signIn(home, { expiresAt: NOW });
  let refreshes = 0;
  const o = office(home, {
    [`POST ${LOGIN}/token`]: async () => {
      refreshes += 1;
      await later();
      return json({ access_token: "access-3", refresh_token: "refresh-3", expires_in: 3600 });
    },
    ...me,
  });
  await Promise.all([call(o, params), call(o, params)]);
  assert.equal(refreshes, 1);
});

async function codeError(reply: Reply): Promise<Error> {
  const o = office(tempHome({ after: () => {} }), { [`POST ${LOGIN}/devicecode`]: reply });
  const error = await call(o, params).then(
    () => undefined,
    (e: unknown) => e,
  );
  assert.ok(error instanceof Error);
  return error;
}

test("the code request reports error and error_description, status, and incomplete answers", async () => {
  assert.equal(
    (
      await codeError(() =>
        json({ error: "invalid_client", error_description: "AADSTS1: bad\r\nTrace ID: x" }, 400),
      )
    ).message,
    "Office: sign-in failed: invalid_client: AADSTS1: bad",
  );
  assert.equal(
    (await codeError(() => json({ error: "x", error_description: "y".repeat(400) }, 400))).message,
    `Office: sign-in failed: x: ${"y".repeat(300)}…`,
  );
  assert.equal(
    (await codeError(() => new Response("<html>", { status: 502 }))).message,
    "Office: sign-in failed: HTTP 502",
  );
  assert.equal(
    (await codeError(() => json({ user_code: "u" }))).message,
    "Office: sign-in failed: the code response is incomplete",
  );
  assert.equal(
    (await codeError(() => new Response("<html>", { status: 200 }))).message,
    "Office: sign-in failed: unparsable response: the body is not JSON",
  );
  assert.equal(
    (
      await codeError(() => {
        throw new TypeError("fetch failed");
      })
    ).message,
    "Office: sign-in failed: network error: fetch failed",
  );
});

test("polling reports error_description and a token answer without access_token", async (t) => {
  const run = async (answer: Response) => {
    const o = office(tempHome(t), {
      [`POST ${LOGIN}/devicecode`]: () => code(),
      [`POST ${LOGIN}/token`]: () => answer,
    });
    return call(o, params, true).then(
      () => "",
      (e: Error) => e.message,
    );
  };
  assert.equal(
    await run(json({ error: "expired_token", error_description: "gone\nmore" }, 400)),
    "Office: sign-in failed: expired_token: gone",
  );
  assert.equal(await run(json({}, 200)), "Office: sign-in failed: no access token");
  assert.equal(await run(new Response("no", { status: 403 })), "Office: sign-in failed: HTTP 403");
});

test("polling goes on after a network failure, a 5xx and a non-JSON body", async (t) => {
  const home = tempHome(t);
  const steps: Reply[] = [
    () => {
      throw new TypeError("fetch failed");
    },
    () => new Response("oops", { status: 503 }),
    () => new Response("<html>", { status: 200 }),
    () => pending(),
    () => tokens(),
  ];
  const o = office(home, {
    [`POST ${LOGIN}/devicecode`]: () => code(),
    [`POST ${LOGIN}/token`]: (request) => (steps.shift() ?? (() => tokens()))(request),
    ...me,
  });
  const { text } = await call(o, params, true);
  assert.match(text, /No items/);
  assert.equal(steps.length, 0);
});

test("a failing poll still ends when expires_in passes", async (t) => {
  const o = office(tempHome(t), {
    [`POST ${LOGIN}/devicecode`]: () => code({ expires_in: 60 }),
    [`POST ${LOGIN}/token`]: () => new Response("x", { status: 500 }),
  });
  await assert.rejects(call(o, params, true), {
    message: "Office: sign-in failed: the code expired",
  });
});

test("invalid expires_in and interval fall back to 900 and 5", async (t) => {
  const o = office(tempHome(t), {
    [`POST ${LOGIN}/devicecode`]: () => code({ expires_in: -3, interval: "fast" }),
    [`POST ${LOGIN}/token`]: () => pending(),
  });
  await assert.rejects(call(o, params), (e: Error) => /expires in 15 min\)\./.test(e.message));
  const zero = office(tempHome(t), {
    [`POST ${LOGIN}/devicecode`]: () => code({ expires_in: 0, interval: 0 }),
    [`POST ${LOGIN}/token`]: () => pending(),
  });
  await assert.rejects(call(zero, params), (e: Error) => /expires in 15 min\)\./.test(e.message));
});

test("a call that joins a running sign-in sees the minutes left", async (t) => {
  const fake = fakeFetch({
    [`POST ${LOGIN}/devicecode`]: () => code(),
    [`POST ${LOGIN}/token`]: () => pending(),
  });
  let clock = NOW;
  let release: () => void = () => {};
  const gate = new Promise<void>((resolve) => (release = resolve));
  const auth = new Auth({
    fetch: fake.fetch,
    now: () => clock,
    sleep: async (ms, signal) => {
      await gate;
      signal.throwIfAborted();
      clock += ms;
    },
    homeDir: tempHome(t),
    config: () => CONFIG,
  });
  const prompter = (): Prompter => ({ hasUI: false, notify: () => {} });
  const first = await auth.accessToken("work", undefined, prompter()).catch((e: Error) => e);
  assert.match(String(first), /expires in 15 min\)\./);
  clock += 6 * 60_000 + 1000;
  const second = await auth.accessToken("work", undefined, prompter()).catch((e: Error) => e);
  assert.match(String(second), /expires in 9 min\)\./);
  auth.logout("work");
  release();
});

test("a failed sign-in started without a UI is the next call's error, followed by a new sign-in", async (t) => {
  const o = office(tempHome(t), {
    [`POST ${LOGIN}/devicecode`]: () => code(),
    [`POST ${LOGIN}/token`]: () => json({ error: "authorization_declined" }, 400),
  });
  await assert.rejects(call(o, params), (e: Error) =>
    e.message.endsWith("Then call Office again."),
  );
  await settle();
  const next = await call(o, params).then(
    () => "",
    (e: Error) => e.message,
  );
  assert.match(
    next,
    /^Office: sign-in failed: authorization_declined\nOffice: sign in to Microsoft 365 .* Then call Office again\.$/,
  );
  assert.equal(o.requests.filter((r) => r.url.endsWith("/devicecode")).length, 2);
  o.auth.logout("work");
});

test("with a UI, the earlier failure is notified as an error and a new sign-in starts", async (t) => {
  let declined = true;
  const o = office(tempHome(t), {
    [`POST ${LOGIN}/devicecode`]: () => code(),
    [`POST ${LOGIN}/token`]: () =>
      declined ? json({ error: "authorization_declined" }, 400) : tokens(),
    ...me,
  });
  await assert.rejects(call(o, params));
  await settle();
  declined = false;
  const { notices, text } = await call(o, params, true);
  assert.deepEqual(notices[0], {
    message: "Office: sign-in failed: authorization_declined",
    level: "error",
  });
  assert.equal(notices[1]?.level, "info");
  assert.match(text, /No items/);
});

test("the unreadable-store notice is used up only when shown, at level warning", async (t) => {
  const home = tempHome(t);
  mkdirSync(dirname(storePath(home)), { recursive: true });
  writeFileSync(storePath(home), "{not json");
  const o = office(home, {
    [`POST ${LOGIN}/devicecode`]: () => code(),
    [`POST ${LOGIN}/token`]: () => pending(),
  });
  const notices: Notice[] = [];
  const notify = (message: string, level: string) => notices.push({ message, level });
  await assert.rejects(o.auth.accessToken("work", undefined, { hasUI: false, notify }));
  assert.deepEqual(notices, []);
  o.auth.account("work", notify);
  o.auth.account("work", notify);
  assert.deepEqual(notices, [
    { message: `Office: ignored the unreadable token store ${storePath(home)}`, level: "warning" },
  ]);
  o.auth.logout("work");
});

import assert from "node:assert/strict";
import { mkdirSync, writeFileSync } from "node:fs";
import { dirname } from "node:path";
import { test } from "node:test";

import {
  LOGIN,
  GRAPH,
  NOW,
  call,
  callWithUI,
  json,
  office,
  piDentDirOf,
  signIn,
  tempHome,
  until,
  type Reply,
} from "./helpers.ts";
import { storePath, readStore } from "../lib/store.ts";

/** specs/office.md#device-sign-in: cancellation, logout, joining, unseen sign-ins. */

const params = { service: "teams", action: "list_teams" };
const me: Record<string, Reply> = {
  [`GET ${GRAPH}/me/joinedTeams`]: () => json({ value: [] }),
};
const code = () =>
  json({
    device_code: "dev-1",
    user_code: "ABCD-1234",
    verification_uri: "https://microsoft.com/devicelogin",
    expires_in: 900,
    interval: 5,
  });
const pending = () => json({ error: "authorization_pending" }, 400);
const tokens = () => json({ access_token: "a", refresh_token: "r", expires_in: 3600 });
const later = () => new Promise((resolve) => setImmediate(resolve));
const settle = async () => {
  for (let i = 0; i < 20; i++) await later();
};

/** Collects unhandled rejections while `run` and a few ticks pass. */
async function unhandledDuring(run: () => Promise<void>): Promise<unknown[]> {
  const seen: unknown[] = [];
  const listener = (reason: unknown) => seen.push(reason);
  process.on("unhandledRejection", listener);
  try {
    await run();
    await settle();
  } finally {
    process.off("unhandledRejection", listener);
  }
  return seen;
}

test("a pre-aborted signal ends in Office: cancelled without a refresh or an unhandled rejection", async (t) => {
  const home = tempHome(t);
  signIn(home, { expiresAt: NOW });
  const o = office(home, {
    [`POST ${LOGIN}/token`]: () => {
      throw new TypeError("fetch failed");
    },
  });
  const seen = await unhandledDuring(async () => {
    await assert.rejects(call(o, params, false, AbortSignal.abort()), {
      message: "Office: cancelled",
    });
  });
  assert.deepEqual(seen, []);
  assert.equal(o.requests.length, 0);
});

test("a refresh that fails after its caller stopped waiting is not an unhandled rejection", async (t) => {
  const home = tempHome(t);
  signIn(home, { expiresAt: NOW });
  const o = office(home, {
    [`POST ${LOGIN}/token`]: async () => {
      await settle();
      throw new TypeError("fetch failed");
    },
  });
  const controller = new AbortController();
  const seen = await unhandledDuring(async () => {
    const running = call(o, params, false, controller.signal);
    controller.abort();
    await assert.rejects(running, { message: "Office: cancelled" });
  });
  assert.deepEqual(seen, []);
});

test("/office logout during a refresh stops it and the account stays removed", async (t) => {
  const home = tempHome(t);
  signIn(home, { expiresAt: NOW });
  let release: () => void = () => {};
  const gate = new Promise<void>((resolve) => (release = resolve));
  const o = office(home, {
    [`POST ${LOGIN}/token`]: async () => {
      await gate;
      return tokens();
    },
  });
  const running = call(o, params).then(
    () => "",
    (e: Error) => e.message,
  );
  await settle();
  await o.command("logout work", () => {});
  release();
  assert.equal(await running, "Office: sign-in failed: stopped by /office logout");
  await settle();
  assert.deepEqual(readStore(storePath(piDentDirOf(home))).accounts, []);
});

test("the starter's notify shows the outcome after the starter stopped waiting", async (t) => {
  const home = tempHome(t);
  let approved = false;
  const o = office(home, {
    [`POST ${LOGIN}/devicecode`]: () => code(),
    [`POST ${LOGIN}/token`]: async () => {
      await later();
      return approved ? tokens() : pending();
    },
  });
  const notices: { message: string; level: string }[] = [];
  const running = o.auth
    .accessToken("work", undefined, {
      hasUI: true,
      notify: (message, level) => notices.push({ message, level }),
    })
    .catch((e: Error) => e.message);
  assert.match(await running, /ABCD-1234.* Then call Office again\.$/);
  approved = true;
  await until(() => notices.length === 2);
  assert.match(notices[0]?.message ?? "", /ABCD-1234/);
  assert.deepEqual(notices[1], {
    message: "Office: work account signed in as unknown",
    level: "info",
  });
});

test("/office logout during a device sign-in notifies nothing else", async (t) => {
  const home = tempHome(t);
  const o = office(home, {
    [`POST ${LOGIN}/devicecode`]: () => code(),
    [`POST ${LOGIN}/token`]: async () => {
      await later();
      return pending();
    },
  });
  const notices: { message: string; level: string }[] = [];
  const starter = await o.auth
    .accessToken("work", undefined, {
      hasUI: true,
      notify: (message, level) => notices.push({ message, level }),
    })
    .catch((e: Error) => e.message);
  const joiner = await o.auth
    .accessToken("work", undefined, { hasUI: true, notify: () => {} })
    .catch((e: Error) => e.message);
  assert.match(starter, /ABCD-1234.* Then call Office again\.$/);
  assert.match(joiner, /ABCD-1234.* Then call Office again\.$/);
  await settle();
  o.auth.logout("work");
  await settle();
  assert.equal(notices.length, 1);
  assert.match(notices[0]?.message ?? "", /ABCD-1234/);
});

test("a call without a UI joins a sign-in started with a UI", async (t) => {
  const home = tempHome(t);
  let codes = 0;
  const o = office(home, {
    [`POST ${LOGIN}/devicecode`]: () => {
      codes += 1;
      return code();
    },
    [`POST ${LOGIN}/token`]: async () => {
      await later();
      return pending();
    },
  });
  const ui = o.auth.accessToken("work", undefined, { hasUI: true, notify: () => {} });
  ui.catch(() => {});
  await settle();
  const error = await call(o, params).then(
    () => "",
    (e: Error) => e.message,
  );
  assert.equal(codes, 1);
  assert.match(error, /ABCD-1234.* Then call Office again\.$/);
  o.auth.logout("work");
  await ui.catch(() => {});
});

test("a sign-in whose callers all stopped before the code request returned is stopped unseen", async (t) => {
  const home = tempHome(t);
  let release: () => void = () => {};
  const gate = new Promise<void>((resolve) => (release = resolve));
  const o = office(home, {
    [`POST ${LOGIN}/devicecode`]: async () => {
      await gate;
      return code();
    },
    [`POST ${LOGIN}/token`]: () => pending(),
  });
  const notices: string[] = [];
  const controller = new AbortController();
  const running = o.auth
    .accessToken("work", controller.signal, {
      hasUI: true,
      notify: (message) => notices.push(message),
    })
    .catch((e: Error) => e.message);
  await settle();
  controller.abort();
  assert.equal(await running, "Office: cancelled");
  release();
  await settle();
  assert.equal(o.requests.filter((r) => r.url.endsWith("/token")).length, 0);
  assert.deepEqual(notices, []);
  // The next call starts a fresh sign-in; no stale failure is reported to it.
  const next = await call(o, params).then(
    () => "",
    (e: Error) => e.message,
  );
  assert.match(next, /^Office: sign in to Microsoft 365/);
  assert.equal(o.requests.filter((r) => r.url.endsWith("/devicecode")).length, 2);
  o.auth.logout("work");
});

test("polling goes on after 503 with a JSON error and after temporarily_unavailable", async (t) => {
  const steps: Reply[] = [
    () => json({ error: "temporarily_unavailable" }, 503),
    () => json({ error: "temporarily_unavailable" }, 400),
    () => json({ error: "server_error" }, 500),
    () => tokens(),
  ];
  const o = office(tempHome(t), {
    [`POST ${LOGIN}/devicecode`]: () => code(),
    [`POST ${LOGIN}/token`]: (request) => (steps.shift() ?? (() => tokens()))(request),
    ...me,
  });
  const ui = await callWithUI(o, params);
  assert.match(ui.error, /ABCD-1234.* Then call Office again\.$/);
  await until(() => ui.notices.length === 2);
  assert.equal(steps.length, 0);
  const { text } = await call(o, params);
  assert.match(text, /No items/);
});

test("invisible characters are removed from the error of a sign-in failure", async (t) => {
  const o = office(tempHome(t), {
    [`POST ${LOGIN}/devicecode`]: () => json({ error: "in\u200bvalid\u202e_client" }, 400),
  });
  await assert.rejects(call(o, params), { message: "Office: sign-in failed: invalid_client" });
});

test("a command without a UI does not use up the unreadable-store notice", async (t) => {
  const home = tempHome(t);
  mkdirSync(dirname(storePath(piDentDirOf(home))), { recursive: true });
  writeFileSync(storePath(piDentDirOf(home)), "{not json");
  const o = office(home, {});
  await o.command("status");
  const notices: string[] = [];
  await o.command("status", (message) => notices.push(message));
  assert.match(notices[0] ?? "", /^Office: ignored the unreadable token store/);
  assert.equal(
    o.auth.account("work", (message) => notices.push(message)),
    undefined,
  );
  assert.equal(notices.filter((n) => n.startsWith("Office: ignored the unreadable")).length, 1);
});

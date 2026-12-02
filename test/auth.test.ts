import assert from "node:assert/strict";
import { readFileSync, statSync, writeFileSync, mkdirSync } from "node:fs";
import { dirname } from "node:path";
import { test } from "node:test";

import { readStore, storePath } from "../lib/store.ts";
import {
  GRAPH,
  LOGIN,
  NOW,
  call,
  idToken,
  json,
  office,
  signIn,
  tempHome,
  type Reply,
} from "./helpers.ts";

/** specs/office.md#sign-in */

const me: Record<string, Reply> = {
  [`GET ${GRAPH}/me/joinedTeams`]: () => json({ value: [] }),
};
const params = { service: "teams", action: "list_teams" };

function deviceRoutes(pollAnswers: Response[]): Record<string, Reply> {
  return {
    [`POST ${LOGIN}/devicecode`]: () =>
      json({
        device_code: "dev-1",
        user_code: "ABCD-1234",
        verification_uri: "https://microsoft.com/devicelogin",
        expires_in: 900,
        interval: 5,
      }),
    [`POST ${LOGIN}/token`]: () =>
      pollAnswers.shift() ?? json({ error: "authorization_pending" }, 400),
    ...me,
  };
}

const PROMPT =
  "Office: sign in to Microsoft 365: open https://microsoft.com/devicelogin and enter the code ABCD-1234 (expires in 15 min).";

test("a stored, unexpired token is used without sign-in", async (t) => {
  const home = tempHome(t);
  signIn(home);
  const o = office(home, me);
  const { text } = await call(o, params);
  assert.equal(text, "Office: teams.list_teams\nNo items.");
  assert.equal(o.requests[0]?.headers.authorization, "Bearer access-1");
  assert.match(o.requests[0]?.headers["user-agent"] ?? "", /^pi-dent-office\/\d/);
});

test("without a UI, the prompt is the tool error and polling stores the account", async (t) => {
  const home = tempHome(t);
  const tokens = json({
    access_token: "access-2",
    refresh_token: "refresh-2",
    expires_in: 3600,
    id_token: idToken({ preferred_username: "ada@example.com" }),
  });
  const o = office(home, deviceRoutes([json({ error: "authorization_pending" }, 400), tokens]));
  await assert.rejects(call(o, params), { message: `${PROMPT} Then call Office again.` });
  const form = new URLSearchParams(o.requests[0]?.body);
  assert.match(form.get("scope") ?? "", /offline_access/);
  for (let i = 0; i < 20 && readStore(storePath(home)).accounts.length === 0; i++) {
    await new Promise((resolve) => setImmediate(resolve));
  }
  const [stored] = readStore(storePath(home)).accounts;
  assert.equal(stored?.username, "ada@example.com");
  assert.equal(stored?.refreshToken, "refresh-2");
  assert.equal(statSync(storePath(home)).mode & 0o777, 0o600);
  assert.equal(statSync(dirname(storePath(home))).mode & 0o777, 0o700);
  const { text } = await call(o, params);
  assert.equal(text, "Office: teams.list_teams\nNo items.");
});

test("with a UI, the prompt is notified and shown, and the call waits for the sign-in", async (t) => {
  const home = tempHome(t);
  const o = office(
    home,
    deviceRoutes([
      json({ error: "slow_down" }, 400),
      json({ access_token: "a", expires_in: 3600 }),
    ]),
  );
  const { text, notices, updates } = await call(o, params, true);
  assert.equal(text, "Office: teams.list_teams\nNo items.");
  assert.deepEqual(notices[0], { message: PROMPT, level: "info" });
  assert.deepEqual(updates, [PROMPT]);
  assert.equal(readStore(storePath(home)).accounts[0]?.username, "unknown");
});

test("a declined sign-in is the error of the waiting call", async (t) => {
  const home = tempHome(t);
  const o = office(home, deviceRoutes([json({ error: "authorization_declined" }, 400)]));
  await assert.rejects(call(o, params, true), {
    message: "Office: sign-in failed: authorization_declined",
  });
});

test("the code expires after expires_in", async (t) => {
  const home = tempHome(t);
  const o = office(
    home,
    deviceRoutes(Array.from({ length: 400 }, () => json({ error: "authorization_pending" }, 400))),
  );
  await assert.rejects(call(o, params, true), {
    message: "Office: sign-in failed: the code expired",
  });
});

test("an expired access token is refreshed and stored", async (t) => {
  const home = tempHome(t);
  signIn(home, { expiresAt: NOW + 30_000 });
  const o = office(home, {
    [`POST ${LOGIN}/token`]: () =>
      json({ access_token: "access-3", refresh_token: "refresh-3", expires_in: 3600 }),
    ...me,
  });
  await call(o, params);
  const form = new URLSearchParams(o.requests[0]?.body);
  assert.equal(form.get("grant_type"), "refresh_token");
  assert.equal(form.get("refresh_token"), "refresh-1");
  assert.equal(o.requests[1]?.headers.authorization, "Bearer access-3");
  const [stored] = readStore(storePath(home)).accounts;
  assert.equal(stored?.refreshToken, "refresh-3");
  assert.equal(stored?.username, "ada@example.com");
});

test("invalid_grant removes the account and starts a device sign-in", async (t) => {
  const home = tempHome(t);
  signIn(home, { expiresAt: NOW });
  let refreshes = 0;
  const routes = deviceRoutes([]);
  const o = office(home, {
    ...routes,
    [`POST ${LOGIN}/token`]: (request) => {
      if (new URLSearchParams(request.body).get("grant_type") === "refresh_token") {
        refreshes += 1;
        return json(
          { error: "invalid_grant", error_description: "AADSTS70043: expired\r\nTrace ID: x" },
          400,
        );
      }
      return json({ error: "authorization_pending" }, 400);
    },
  });
  await assert.rejects(call(o, params), { message: `${PROMPT} Then call Office again.` });
  assert.equal(refreshes, 1);
  assert.equal(readStore(storePath(home)).accounts.length, 0);
  o.auth.logout();
});

test("another refresh failure is the tool error, with the first line of the description", async (t) => {
  const home = tempHome(t);
  signIn(home, { expiresAt: NOW });
  const o = office(home, {
    [`POST ${LOGIN}/token`]: () =>
      json(
        { error: "invalid_client", error_description: "AADSTS7000218: bad client\r\nTrace ID: x" },
        401,
      ),
  });
  await assert.rejects(call(o, params), {
    message: "Office: sign-in failed: invalid_client: AADSTS7000218: bad client",
  });
});

test("tokens never appear in an error", async (t) => {
  const home = tempHome(t);
  signIn(home);
  const o = office(home, {
    [`GET ${GRAPH}/me/joinedTeams`]: () => json({ error: { code: "x", message: "m" } }, 500),
  });
  await assert.rejects(call(o, params), (error: Error) => !error.message.includes("access-1"));
});

test("/office: status, logout, usage", async (t) => {
  const home = tempHome(t);
  signIn(home);
  const o = office(home, {});
  const notices: string[] = [];
  const notify = (message: string) => notices.push(message);
  await o.command("", notify);
  await o.command("logout", notify);
  await o.command("status", notify);
  await o.command("bogus", notify);
  assert.deepEqual(notices, [
    "Office: signed in as ada@example.com (tenant organizations, client 14d82eec-204b-4c2f-b7e8-296a70dab67e)",
    "Office: signed out",
    "Office: not signed in",
    "Office: usage: /office login | logout | status",
  ]);
});

test("an unreadable store is reported once and counts as no account", async (t) => {
  const home = tempHome(t);
  mkdirSync(dirname(storePath(home)), { recursive: true });
  writeFileSync(storePath(home), "{not json");
  const o = office(home, {});
  const notices: string[] = [];
  await o.command("status", (message) => notices.push(message));
  assert.deepEqual(notices, [
    `Office: ignored the unreadable token store ${storePath(home)}`,
    "Office: not signed in",
  ]);
  assert.equal(readFileSync(storePath(home), "utf8"), "{not json");
});

import assert from "node:assert/strict";
import { readFileSync, statSync, writeFileSync, mkdirSync } from "node:fs";
import { dirname } from "node:path";
import { test } from "node:test";

import { USAGE } from "../lib/office.ts";
import { readStore, storePath } from "../lib/store.ts";
import {
  GRAPH,
  LOGIN,
  NOW,
  call,
  callWithUI,
  idToken,
  json,
  office,
  piDentDirOf,
  signIn,
  tempHome,
  until,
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
  "Office: sign in to Microsoft 365 (work account): open https://microsoft.com/devicelogin and enter the code ABCD-1234 (expires in 15 min).";

test("a stored, unexpired token is used without sign-in", async (t) => {
  const home = tempHome(t);
  signIn(home);
  const o = office(home, me);
  const { text } = await call(o, params);
  assert.equal(text, "Office: teams.list_teams (work account)\nNo items.");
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
  for (let i = 0; i < 20 && readStore(storePath(piDentDirOf(home))).accounts.length === 0; i++) {
    await new Promise((resolve) => setImmediate(resolve));
  }
  const [stored] = readStore(storePath(piDentDirOf(home))).accounts;
  assert.equal(stored?.username, "ada@example.com");
  assert.equal(stored?.refreshToken, "refresh-2");
  assert.equal(statSync(storePath(piDentDirOf(home))).mode & 0o777, 0o600);
  assert.equal(statSync(dirname(storePath(piDentDirOf(home)))).mode & 0o777, 0o700);
  const { text } = await call(o, params);
  assert.equal(text, "Office: teams.list_teams (work account)\nNo items.");
});

test("with a UI, the prompt is notified and shown, the call ends at once, and the outcome follows", async (t) => {
  const home = tempHome(t);
  const o = office(
    home,
    deviceRoutes([
      json({ error: "slow_down" }, 400),
      json({ access_token: "a", expires_in: 3600 }),
    ]),
  );
  const { error, notices, updates } = await callWithUI(o, params);
  assert.equal(error, `${PROMPT} Then call Office again.`);
  assert.deepEqual(notices[0], { message: PROMPT, level: "info" });
  assert.deepEqual(updates, [PROMPT]);
  await until(() => notices.length === 2);
  assert.deepEqual(notices[1], {
    message: "Office: work account signed in as unknown",
    level: "info",
  });
  assert.equal(readStore(storePath(piDentDirOf(home))).accounts[0]?.username, "unknown");
  const { text } = await call(o, params);
  assert.equal(text, "Office: teams.list_teams (work account)\nNo items.");
});

test("a declined sign-in after the call returned is notified at level error", async (t) => {
  const home = tempHome(t);
  const o = office(home, deviceRoutes([json({ error: "authorization_declined" }, 400)]));
  const { error, notices } = await callWithUI(o, params);
  assert.equal(error, `${PROMPT} Then call Office again.`);
  await until(() => notices.length === 2);
  assert.deepEqual(notices[1], {
    message: "Office: sign-in failed: authorization_declined",
    level: "error",
  });
});

test("the code expires after expires_in, notified to the starter at level error", async (t) => {
  const home = tempHome(t);
  const o = office(
    home,
    deviceRoutes(Array.from({ length: 400 }, () => json({ error: "authorization_pending" }, 400))),
  );
  const { error, notices } = await callWithUI(o, params);
  assert.equal(error, `${PROMPT} Then call Office again.`);
  await until(() => notices.length === 2);
  assert.deepEqual(notices[1], {
    message: "Office: sign-in failed: the code expired",
    level: "error",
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
  const [stored] = readStore(storePath(piDentDirOf(home))).accounts;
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
  assert.equal(readStore(storePath(piDentDirOf(home))).accounts.length, 0);
  o.auth.logout("work");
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

test("/office: status lists both kinds, logout, usage", async (t) => {
  const home = tempHome(t);
  signIn(home);
  const o = office(home, {});
  const notices: string[] = [];
  const notify = (message: string) => notices.push(message);
  await o.command("", notify);
  await o.command("logout work", notify);
  await o.command("status", notify);
  await o.command("bogus", notify);
  await o.command("login school", notify);
  assert.deepEqual(notices, [
    "Office: work account signed in as ada@example.com (tenant organizations, client 14d82eec-204b-4c2f-b7e8-296a70dab67e)\nOffice: personal account not signed in\nOffice: default account work",
    "Office: work account signed out",
    "Office: work account not signed in\nOffice: personal account not signed in\nOffice: default account work",
    USAGE,
    USAGE,
  ]);
});

test("/office login reports the outcome once", async (t) => {
  const home = tempHome(t);
  const o = office(
    home,
    deviceRoutes([
      json({
        access_token: "a",
        expires_in: 3600,
        id_token: idToken({ preferred_username: "ada@example.com" }),
      }),
    ]),
  );
  const notices: string[] = [];
  await o.command("login", (message) => notices.push(message));
  assert.deepEqual(notices, [PROMPT, "Office: work account signed in as ada@example.com"]);
});

test("an unreadable store is reported once and counts as no account", async (t) => {
  const home = tempHome(t);
  mkdirSync(dirname(storePath(piDentDirOf(home))), { recursive: true });
  writeFileSync(storePath(piDentDirOf(home)), "{not json");
  const o = office(home, {});
  const notices: string[] = [];
  await o.command("status", (message) => notices.push(message));
  assert.deepEqual(notices, [
    `Office: ignored the unreadable token store ${storePath(piDentDirOf(home))}`,
    "Office: work account not signed in\nOffice: personal account not signed in\nOffice: default account work",
  ]);
  assert.equal(readFileSync(storePath(piDentDirOf(home)), "utf8"), "{not json");
});

test("a malformed account entry makes the store unreadable, not silently smaller", (t) => {
  const home = tempHome(t);
  mkdirSync(dirname(storePath(piDentDirOf(home))), { recursive: true });
  writeFileSync(
    storePath(piDentDirOf(home)),
    JSON.stringify({ version: 1, accounts: [{ clientId: 1 }] }),
  );
  assert.equal(readStore(storePath(piDentDirOf(home))).unreadable, true);
});

test("personal and work accounts are stored side by side; personal uses the consumers tenant", async (t) => {
  const home = tempHome(t);
  signIn(home);
  const personalLogin = "https://login.microsoftonline.com/consumers/oauth2/v2.0";
  const o = office(home, {
    [`POST ${personalLogin}/devicecode`]: () =>
      json({
        device_code: "d",
        user_code: "P-1",
        verification_uri: "https://www.microsoft.com/link",
        expires_in: 900,
      }),
    [`POST ${personalLogin}/token`]: () =>
      json({
        access_token: "personal-1",
        refresh_token: "r",
        expires_in: 3600,
        id_token: idToken({ preferred_username: "me@outlook.com" }),
      }),
    ...me,
  });
  const notices: string[] = [];
  await o.command("login personal", (message) => notices.push(message));
  assert.equal(notices[1], "Office: personal account signed in as me@outlook.com");
  assert.match(
    new URLSearchParams(o.requests[0]?.body).get("scope") ?? "",
    /^User\.Read Mail\.ReadWrite .*Files\.ReadWrite\.All offline_access/,
  );
  assert.deepEqual(
    readStore(storePath(piDentDirOf(home)))
      .accounts.map((a) => a.tenant)
      .toSorted(),
    ["consumers", "organizations"],
  );
});

test("the default account is the only signed-in kind, else work", async (t) => {
  const home = tempHome(t);
  signIn(home, { tenant: "consumers", accessToken: "personal-1" });
  const o = office(home, {
    [`GET ${GRAPH}/me/mailFolders/inbox/messages`]: () => json({ value: [] }),
  });
  const { text } = await call(o, { service: "outlook", action: "list_messages" });
  assert.equal(text, "Office: outlook.list_messages (personal account)\nNo items.");
  assert.equal(o.requests[0]?.headers.authorization, "Bearer personal-1");
  assert.equal(o.auth.defaultKind(), "personal");
});

test("personal accounts are refused Teams and SharePoint sites and search before sign-in", async (t) => {
  const home = tempHome(t);
  const o = office(home, {});
  for (const [service, action] of [
    ["teams", "list_chats"],
    ["sharepoint", "search"],
    ["sharepoint", "list_sites"],
  ]) {
    await assert.rejects(call(o, { service, action, account: "personal", query: "q" } as never), {
      message: `Office: ${service}.${action} is not available for personal accounts`,
    });
  }
  await assert.rejects(
    call(o, { service: "outlook", action: "list_messages", account: "school" } as never),
    {
      message: "Office: account must be one of work, personal",
    },
  );
  assert.equal(o.requests.length, 0);
});

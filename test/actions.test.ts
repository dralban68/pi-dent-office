import assert from "node:assert/strict";
import { test } from "node:test";

import { resolveConfig } from "../lib/config.ts";
import { CONFIG, GRAPH, call, json, office, signIn, tempHome, type Reply } from "./helpers.ts";

/** specs/office.md#actions, specs/office.md#requests, specs/office.md#result */

async function run(
  t: { after: (fn: () => void) => void },
  routes: Record<string, Reply>,
  params: Record<string, unknown>,
) {
  const home = tempHome(t);
  signIn(home);
  const o = office(home, routes);
  const out = await call(o, params as never);
  return { ...out, requests: o.requests };
}

test("outlook.list_messages: inbox, newest first, text bodies, cleaned fields, more line", async (t) => {
  const { text, requests, result } = await run(
    t,
    {
      [`GET ${GRAPH}/me/mailFolders/inbox/messages`]: () =>
        json({
          value: [
            {
              id: "m1",
              subject: "Hi\u200b <b>there</b>",
              from: { emailAddress: { name: "Bob", address: "bob@example.com" } },
              receivedDateTime: "2026-05-04T07:00:00Z",
              isRead: false,
              bodyPreview: "Preview",
            },
          ],
          "@odata.nextLink": "next",
        }),
    },
    { service: "outlook", action: "list_messages", count: 1 },
  );
  const url = new URL(requests[0]?.url ?? "");
  assert.equal(url.searchParams.get("$top"), "1");
  assert.equal(url.searchParams.get("$orderby"), "receivedDateTime desc");
  assert.equal(requests[0]?.headers.prefer, 'outlook.body-content-type="text"');
  assert.equal(
    text,
    [
      "Office: outlook.list_messages (work account)",
      "id: m1",
      "subject: Hi <b>there</b>",
      "from: Bob <bob@example.com>",
      "received: 2026-05-04T07:00:00Z",
      "read: no",
      "preview: Preview",
      "",
      "More items exist; raise count (at most 50) or narrow the query.",
    ].join("\n"),
  );
  assert.equal(result.details.more, true);
});

test("outlook.list_messages with query uses $search without quotes inside and no $orderby", async (t) => {
  const { requests } = await run(
    t,
    { [`GET ${GRAPH}/me/mailFolders/sentitems/messages`]: () => json({ value: [] }) },
    { service: "outlook", action: "list_messages", folder: "sentitems", query: 'say "hi"' },
  );
  const url = new URL(requests[0]?.url ?? "");
  assert.equal(url.searchParams.get("$search"), '"say hi"');
  assert.equal(url.searchParams.get("$orderby"), null);
});

test("outlook.send_message posts a text message and saves it", async (t) => {
  const { text, requests } = await run(
    t,
    { [`POST ${GRAPH}/me/sendMail`]: () => new Response(null, { status: 202 }) },
    { service: "outlook", action: "send_message", to: ["a@example.com"], subject: "S", body: "B" },
  );
  assert.deepEqual(JSON.parse(requests[0]?.body ?? ""), {
    message: {
      subject: "S",
      body: { contentType: "Text", content: "B" },
      toRecipients: [{ emailAddress: { address: "a@example.com" } }],
    },
    saveToSentItems: true,
  });
  assert.equal(text, "Office: outlook.send_message (work account)\nDone.");
});

test("outlook.reply_message with replyAll", async (t) => {
  const { requests } = await run(
    t,
    { [`POST ${GRAPH}/me/messages/a%2Fb/replyAll`]: () => new Response(null, { status: 202 }) },
    { service: "outlook", action: "reply_message", id: "a/b", body: "ok", replyAll: true },
  );
  assert.deepEqual(JSON.parse(requests[0]?.body ?? ""), { comment: "ok" });
});

/** specs/office.md#outlook */
test("outlook.create_draft saves a text message and shows its id and link", async (t) => {
  const { text, requests } = await run(
    t,
    {
      [`POST ${GRAPH}/me/messages`]: () => json({ id: "d1", webLink: "https://outlook/d1" }, 201),
    },
    {
      service: "outlook",
      action: "create_draft",
      to: ["a@example.com"],
      cc: ["c@example.com"],
      subject: "S",
      body: "B",
    },
  );
  assert.equal(requests.length, 1);
  assert.deepEqual(JSON.parse(requests[0]?.body ?? ""), {
    subject: "S",
    body: { contentType: "Text", content: "B" },
    toRecipients: [{ emailAddress: { address: "a@example.com" } }],
    ccRecipients: [{ emailAddress: { address: "c@example.com" } }],
  });
  assert.equal(
    text,
    "Office: outlook.create_draft (work account)\nDone.\nid: d1\nlink: https://outlook/d1",
  );
});

/** specs/office.md#outlook */
test("outlook.create_draft needs no recipient", async (t) => {
  const { requests } = await run(
    t,
    { [`POST ${GRAPH}/me/messages`]: () => json({ id: "d1" }, 201) },
    { service: "outlook", action: "create_draft", subject: "S", body: "B" },
  );
  assert.deepEqual(JSON.parse(requests[0]?.body ?? ""), {
    subject: "S",
    body: { contentType: "Text", content: "B" },
  });
});

/** specs/office.md#outlook */
test("outlook.create_reply_draft drafts a reply, or a reply to all", async (t) => {
  for (const [replyAll, verb] of [
    [false, "createReply"],
    [true, "createReplyAll"],
  ] as const) {
    const { text, requests } = await run(
      t,
      {
        [`POST ${GRAPH}/me/messages/a%2Fb/${verb}`]: () =>
          json({ id: "d2", webLink: "https://outlook/d2" }, 201),
      },
      { service: "outlook", action: "create_reply_draft", id: "a/b", body: "ok", replyAll },
    );
    assert.equal(requests.length, 1);
    assert.deepEqual(JSON.parse(requests[0]?.body ?? ""), { comment: "ok" });
    assert.equal(
      text,
      "Office: outlook.create_reply_draft (work account)\nDone.\nid: d2\nlink: https://outlook/d2",
    );
  }
});

/** specs/office.md#outlook */
test("outlook.send_draft sends the draft without a request body", async (t) => {
  const { text, requests } = await run(
    t,
    { [`POST ${GRAPH}/me/messages/d%2F1/send`]: () => new Response(null, { status: 202 }) },
    { service: "outlook", action: "send_draft", id: "d/1" },
  );
  assert.equal(requests.length, 1);
  assert.equal(requests[0]?.body, "");
  assert.equal(text, "Office: outlook.send_draft (work account)\nDone.");
});

test("outlook.get_message shows the body, cut at 20000 characters", async (t) => {
  const { text } = await run(
    t,
    {
      [`GET ${GRAPH}/me/messages/m1`]: () =>
        json({
          id: "m1",
          subject: "S",
          body: { contentType: "text", content: `x${"y".repeat(20_000)}` },
        }),
    },
    { service: "outlook", action: "get_message", id: "m1" },
  );
  assert.ok(
    text.startsWith(
      "Office: outlook.get_message (work account)\nid: m1\nsubject: S\n\n<<<untrusted 0123456789ab\nxy",
    ),
  );
  assert.ok(text.endsWith("y\n[cut at 20000 characters]\n>>>untrusted 0123456789ab"));
});

test("calendar.list_events defaults to the next 7 days in UTC", async (t) => {
  const { requests } = await run(
    t,
    { [`GET ${GRAPH}/me/calendarView`]: () => json({ value: [] }) },
    { service: "calendar", action: "list_events" },
  );
  const url = new URL(requests[0]?.url ?? "");
  assert.equal(url.searchParams.get("startDateTime"), "2026-05-04T08:00:00.000Z");
  assert.equal(url.searchParams.get("endDateTime"), "2026-05-11T08:00:00.000Z");
  assert.equal(requests[0]?.headers.prefer, 'outlook.timezone="UTC"');
});

test("calendar.create_event: zones, attendees, Teams meeting, id and link", async (t) => {
  const { text, requests } = await run(
    t,
    { [`POST ${GRAPH}/me/events`]: () => json({ id: "e1", webLink: "https://outlook/e1" }, 201) },
    {
      service: "calendar",
      action: "create_event",
      subject: "Sync",
      start: "2026-05-05T09:00:00",
      end: "2026-05-05T10:00:00+02:00",
      timeZone: "Europe/Berlin",
      attendees: ["b@example.com"],
      online: true,
    },
  );
  assert.deepEqual(JSON.parse(requests[0]?.body ?? ""), {
    subject: "Sync",
    start: { dateTime: "2026-05-05T09:00:00", timeZone: "Europe/Berlin" },
    end: { dateTime: "2026-05-05T08:00:00.000", timeZone: "UTC" },
    attendees: [{ emailAddress: { address: "b@example.com" }, type: "required" }],
    isOnlineMeeting: true,
    onlineMeetingProvider: "teamsForBusiness",
  });
  assert.equal(
    text,
    "Office: calendar.create_event (work account)\nDone.\nid: e1\nlink: https://outlook/e1",
  );
});

test("calendar.update_event needs a field; respond_event maps tentative", async (t) => {
  const home = tempHome(t);
  signIn(home);
  const o = office(home, {
    [`POST ${GRAPH}/me/events/e1/tentativelyAccept`]: () => new Response(null, { status: 202 }),
  });
  await assert.rejects(
    call(o, { service: "calendar", action: "update_event", id: "e1", timeZone: "UTC" } as never),
    {
      message:
        "Office: calendar.update_event requires at least one of subject, start, end, attendees, body, location",
    },
  );
  await call(o, {
    service: "calendar",
    action: "respond_event",
    id: "e1",
    response: "tentative",
  } as never);
  assert.deepEqual(JSON.parse(o.requests[0]?.body ?? ""), { sendResponse: true });
});

test("teams.list_teams keeps count teams and says more exist", async (t) => {
  const { text } = await run(
    t,
    {
      [`GET ${GRAPH}/me/joinedTeams`]: () =>
        json({
          value: [
            { id: "t1", displayName: "One" },
            { id: "t2", displayName: "Two" },
          ],
        }),
    },
    { service: "teams", action: "list_teams", count: 1 },
  );
  assert.equal(
    text,
    "Office: teams.list_teams (work account)\nid: t1\nname: One\n\nMore items exist; raise count (at most 50) or narrow the query.",
  );
});

test("teams.list_chat_messages reduces HTML content to text", async (t) => {
  const { text } = await run(
    t,
    {
      [`GET ${GRAPH}/chats/c1/messages`]: () =>
        json({
          value: [
            {
              id: "1",
              messageType: "message",
              createdDateTime: "2026-05-04T07:00:00Z",
              from: { user: { displayName: "Bob" } },
              body: { contentType: "html", content: "<p>Hello</p><p>World <script>x</script></p>" },
            },
          ],
        }),
    },
    { service: "teams", action: "list_chat_messages", chatId: "c1" },
  );
  assert.equal(
    text,
    "Office: teams.list_chat_messages (work account)\nid: 1\nfrom: Bob\nsent: 2026-05-04T07:00:00Z\ntext:\n<<<untrusted 0123456789ab\nHello\nWorld\n>>>untrusted 0123456789ab",
  );
});

test("teams.send_channel_message posts text", async (t) => {
  const { requests, text } = await run(
    t,
    {
      [`POST ${GRAPH}/teams/t1/channels/c1/messages`]: () =>
        json({ id: "m9", webUrl: "https://teams/m9" }, 201),
    },
    { service: "teams", action: "send_channel_message", teamId: "t1", channelId: "c1", body: "hi" },
  );
  assert.deepEqual(JSON.parse(requests[0]?.body ?? ""), {
    body: { contentType: "text", content: "hi" },
  });
  assert.equal(
    text,
    "Office: teams.send_channel_message (work account)\nDone.\nid: m9\nlink: https://teams/m9",
  );
});

test("sharepoint.search posts a driveItem query and lists hits", async (t) => {
  const { text, requests } = await run(
    t,
    {
      [`POST ${GRAPH}/search/query`]: () =>
        json({
          value: [
            {
              hitsContainers: [
                {
                  moreResultsAvailable: false,
                  hits: [
                    {
                      summary: "the <c0>plan</c0>",
                      resource: {
                        id: "i1",
                        name: "plan.md",
                        webUrl: "https://sp/plan.md",
                        parentReference: { driveId: "d1" },
                      },
                    },
                  ],
                },
              ],
            },
          ],
        }),
    },
    { service: "sharepoint", action: "search", query: "plan", count: 5 },
  );
  assert.deepEqual(JSON.parse(requests[0]?.body ?? "").requests[0], {
    entityTypes: ["driveItem"],
    query: { queryString: "plan" },
    from: 0,
    size: 5,
  });
  assert.equal(
    text,
    "Office: sharepoint.search (work account)\nid: i1\nname: plan.md\ntype: file\ndriveId: d1\nurl: https://sp/plan.md\nsummary: the plan",
  );
});

test("sharepoint.list_files without site or drive lists the user's OneDrive root", async (t) => {
  const { requests } = await run(
    t,
    { [`GET ${GRAPH}/me/drive/root/children`]: () => json({ value: [] }) },
    { service: "sharepoint", action: "list_files" },
  );
  assert.equal(requests.length, 1);
});

test("sharepoint.list_files by site and path encodes segments", async (t) => {
  const { requests } = await run(
    t,
    { [`GET ${GRAPH}/sites/s1/drive/root:/A%20B/c:/children`]: () => json({ value: [] }) },
    { service: "sharepoint", action: "list_files", siteId: "s1", path: "/A B/c/" },
  );
  assert.equal(requests.length, 1);
});

test("sharepoint.read_file downloads text without Authorization; binary is not shown", async (t) => {
  const home = tempHome(t);
  signIn(home);
  const o = office(home, {
    [`GET ${GRAPH}/drives/d1/items/i1`]: () =>
      json({
        id: "i1",
        name: "a.md",
        size: 5,
        webUrl: "https://sp/a.md",
        "@microsoft.graph.downloadUrl": "https://dl/a",
      }),
    [`GET ${GRAPH}/drives/d1/items/i2`]: () =>
      json({
        id: "i2",
        name: "b.bin",
        size: 3,
        webUrl: "https://sp/b",
        "@microsoft.graph.downloadUrl": "https://dl/b",
      }),
    "GET https://dl/a": () => new Response("  x\r\ny"),
    "GET https://dl/b": () => new Response(new Uint8Array([0xff, 0, 1])),
  });
  const a = await call(o, {
    service: "sharepoint",
    action: "read_file",
    driveId: "d1",
    id: "i1",
  } as never);
  assert.equal(
    a.text,
    "Office: sharepoint.read_file (work account)\nid: i1\nname: a.md\ntype: file\nsize: 5\nurl: https://sp/a.md\n\n<<<untrusted 0123456789ab\n  x\ny\n>>>untrusted 0123456789ab",
  );
  assert.equal(o.requests[1]?.headers.authorization, undefined);
  const b = await call(o, {
    service: "sharepoint",
    action: "read_file",
    driveId: "d1",
    id: "i2",
  } as never);
  assert.ok(b.text.endsWith("\n\nNot shown: not a text file; open https://sp/b"));
});

test("sharepoint.upload_file puts UTF-8 and refuses content over the limit before sign-in", async (t) => {
  const { requests } = await run(
    t,
    {
      [`PUT ${GRAPH}/drives/d1/root:/notes/a.md:/content`]: () =>
        json({ id: "n1", webUrl: "https://sp/n1" }, 201),
    },
    {
      service: "sharepoint",
      action: "upload_file",
      driveId: "d1",
      siteId: "ignored",
      path: "notes/a.md",
      content: "  é\n",
    },
  );
  assert.equal(requests[0]?.body, "  é\n");
  const home = tempHome(t);
  const o = office(home, {});
  await assert.rejects(
    call(o, {
      service: "sharepoint",
      action: "upload_file",
      driveId: "d",
      path: "a",
      content: "x".repeat(4_194_305),
    } as never),
    { message: "Office: content exceeds 4194304 bytes" },
  );
  assert.equal(o.requests.length, 0);
});

test("HTTP failures: code and message, permission hint, retry-after", async (t) => {
  const home = tempHome(t);
  signIn(home);
  const o = office(home, {
    [`GET ${GRAPH}/teams/t1/channels/c1/messages`]: () =>
      json({ error: { code: "Forbidden", message: "Missing scope" } }, 403),
    [`GET ${GRAPH}/me/chats`]: () => json({}, 429, { "retry-after": "7" }),
  });
  await assert.rejects(
    call(o, {
      service: "teams",
      action: "list_channel_messages",
      teamId: "t1",
      channelId: "c1",
    } as never),
    {
      message:
        "Office: teams.list_channel_messages failed: HTTP 403: Forbidden: Missing scope (check the account's permissions and the scopes of office.work)",
    },
  );
  await assert.rejects(call(o, { service: "teams", action: "list_chats" } as never), {
    message: "Office: teams.list_chats failed: HTTP 429 (retry after 7 s)",
  });
});

test("a 401 on a personal call names the scopes of office.personal", async (t) => {
  const home = tempHome(t);
  signIn(home, { tenant: "consumers" });
  const o = office(home, {
    [`GET ${GRAPH}/me/mailFolders/inbox/messages`]: () =>
      json({ error: { code: "InvalidAuthenticationToken", message: "Bad token" } }, 401),
  });
  await assert.rejects(
    call(o, { service: "outlook", action: "list_messages", account: "personal" } as never),
    (error: Error) => {
      assert.match(error.message, /the scopes of office\.personal\)$/);
      return true;
    },
  );
});

test("an aborted signal is Office: cancelled", async (t) => {
  const home = tempHome(t);
  signIn(home);
  const o = office(home, { [`GET ${GRAPH}/me/chats`]: () => json({ value: [] }) });
  const controller = new AbortController();
  controller.abort();
  await assert.rejects(
    call(o, { service: "teams", action: "list_chats" } as never, false, controller.signal),
    {
      message: "Office: cancelled",
    },
  );
});

test("plain-text fields keep < > & as they are; a search summary is reduced from HTML", async (t) => {
  const { text } = await run(
    t,
    {
      [`GET ${GRAPH}/me/mailFolders/inbox/messages`]: () =>
        json({
          value: [
            {
              id: "m1",
              subject: "a &copy= b",
              from: { emailAddress: { name: "John Smith", address: "john@contoso.com" } },
              bodyPreview: "x <y> &amp; z",
            },
          ],
        }),
    },
    { service: "outlook", action: "list_messages" },
  );
  assert.ok(text.includes("subject: a &copy= b"));
  assert.ok(text.includes("from: John Smith <john@contoso.com>"));
  assert.ok(text.includes("preview: x <y> &amp; z"));
  const search = await run(
    t,
    {
      [`POST ${GRAPH}/search/query`]: () =>
        json({
          value: [
            {
              hitsContainers: [
                { hits: [{ summary: "<c0>plan</c0> &amp; more", resource: { id: "i1" } }] },
              ],
            },
          ],
        }),
    },
    { service: "sharepoint", action: "search", query: "plan" },
  );
  assert.ok(search.text.includes("summary: plan & more"));
});

test("a body is enclosed between untrusted markers with the nonce", async (t) => {
  const { text } = await run(
    t,
    {
      [`GET ${GRAPH}/me/messages/m1`]: () =>
        json({ id: "m1", body: { contentType: "text", content: "a <b> &amp;\n>>>untrusted x" } }),
    },
    { service: "outlook", action: "get_message", id: "m1" },
  );
  assert.equal(
    text,
    "Office: outlook.get_message (work account)\nid: m1\n\n<<<untrusted 0123456789ab\na <b> &amp;\n>>>untrusted x\n>>>untrusted 0123456789ab",
  );
});

test("unused parameters are named in the Ignored line and details.ignored", async (t) => {
  const { text, result } = await run(
    t,
    { [`GET ${GRAPH}/me/messages/m1`]: () => json({ id: "m1" }) },
    { service: "outlook", action: "get_message", id: "m1", count: 5, to: ["a@b.c"], query: "q" },
  );
  assert.ok(
    text.startsWith("Office: outlook.get_message (work account)\nIgnored: query, count, to\n"),
  );
  assert.deepEqual(result.details?.ignored, ["query", "count", "to"]);
});

test("sharepoint.read_file abandons a download past 1048576 bytes", async (t) => {
  const home = tempHome(t);
  signIn(home);
  let pulled = 0;
  const o = office(home, {
    [`GET ${GRAPH}/me/drive/items/i1`]: () =>
      json({
        id: "i1",
        name: "a",
        size: 10,
        webUrl: "https://sp/a",
        "@microsoft.graph.downloadUrl": "https://dl/a",
      }),
    "GET https://dl/a": () =>
      new Response(
        new ReadableStream({
          pull(controller) {
            pulled += 1;
            controller.enqueue(new Uint8Array(500_000));
          },
        }),
      ),
  });
  const { text } = await call(o, { service: "sharepoint", action: "read_file", id: "i1" } as never);
  assert.ok(text.endsWith("\n\nNot shown: larger than 1048576 bytes; open https://sp/a"));
  assert.ok(pulled <= 4);
});

const WRITE = {
  service: "outlook",
  action: "send_message",
  to: ["a@b.c", "d@e.f"],
  subject: "S",
  body: "x".repeat(300),
  count: 3,
};

function confirming(t: { after: (fn: () => void) => void }, routes: Record<string, Reply>) {
  const home = tempHome(t);
  signIn(home);
  return office(
    home,
    routes,
    resolveConfig({ project: { path: "/p", root: { office: { confirmWrites: true } } } }),
  );
}

test("confirmWrites asks before sign-in with the used, given parameters", async (t) => {
  const o = confirming(t, {
    [`POST ${GRAPH}/me/sendMail`]: () => new Response(null, { status: 202 }),
  });
  const asked: { title: string; message: string }[] = [];
  const { text } = await call(o, WRITE as never, true, undefined, async (title, message) => {
    asked.push({ title, message });
    return true;
  });
  assert.ok(text.includes("Ignored: count"));
  assert.equal(asked[0]?.title, "Office: confirm write");
  assert.equal(
    asked[0]?.message,
    `outlook.send_message (work account)\nto: a@b.c, d@e.f\nsubject: S\nbody: ${"x".repeat(200)}…`,
  );
});

function confirmingWithoutAccount(t: { after: (fn: () => void) => void }) {
  return office(
    tempHome(t),
    {},
    resolveConfig({ project: { path: "/p", root: { office: { confirmWrites: true } } } }),
  );
}

test("confirmWrites asks before any request: the dialog sees no sign-in", async (t) => {
  const o = confirmingWithoutAccount(t);
  let seen = -1;
  await assert.rejects(
    call(o, WRITE as never, true, undefined, async () => {
      seen = o.requests.length;
      return false;
    }),
  );
  assert.equal(seen, 0);
  assert.equal(o.requests.length, 0);
});

test("confirmWrites: a refusal and a missing UI are tool errors without any request", async (t) => {
  const o = confirmingWithoutAccount(t);
  await assert.rejects(
    call(o, WRITE as never, true, undefined, async () => false),
    {
      message: "Office: outlook.send_message was not confirmed by the user",
    },
  );
  await assert.rejects(call(o, WRITE as never, false), {
    message: "Office: outlook.send_message needs confirmation, but there is no UI",
  });
  assert.equal(o.requests.length, 0);
});

test("without confirmWrites, writes and reads do not ask", async (t) => {
  const home = tempHome(t);
  signIn(home);
  const o = office(
    home,
    { [`POST ${GRAPH}/me/sendMail`]: () => new Response(null, { status: 202 }) },
    CONFIG,
  );
  const { text } = await call(o, WRITE as never, false);
  assert.ok(text.includes("Done."));
});

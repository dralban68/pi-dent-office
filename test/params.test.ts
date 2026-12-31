import assert from "node:assert/strict";
import { test } from "node:test";

import { validate } from "../lib/params.ts";

/** specs/office.md#validation */

const fails = (params: Record<string, unknown>, message: string) =>
  assert.throws(() => validate(params as never), { message });

test("service and action are checked first, in order", () => {
  fails(
    { service: "excel", action: "x" },
    "Office: service must be one of outlook, calendar, teams, sharepoint",
  );
  fails(
    { service: "outlook", action: "list_events" },
    "Office: outlook has no action list_events; use one of list_messages, get_message, send_message, reply_message, create_draft, create_reply_draft, send_draft, list_attachments, download_attachment",
  );
});

test("the first missing required parameter is named", () => {
  fails(
    { service: "outlook", action: "send_message", to: [], subject: "s" },
    "Office: outlook.send_message requires to",
  );
  fails(
    { service: "outlook", action: "get_message", id: "  " },
    "Office: outlook.get_message requires id",
  );
  fails({ service: "sharepoint", action: "read_file" }, "Office: sharepoint.read_file requires id");
  fails(
    { service: "sharepoint", action: "upload_file", driveId: "d", path: "a.txt" },
    "Office: sharepoint.upload_file requires content",
  );
});

test("count, dates and response are checked", () => {
  fails(
    { service: "teams", action: "list_chats", count: 51 },
    "Office: count must be an integer from 1 to 50",
  );
  fails(
    { service: "calendar", action: "list_events", start: "tomorrow" },
    "Office: start must be an ISO 8601 date-time",
  );
  fails(
    {
      service: "calendar",
      action: "list_events",
      start: "2026-05-04T10:00:00Z",
      end: "2026-05-04T09:00:00Z",
    },
    "Office: end must be after start",
  );
  fails(
    { service: "calendar", action: "respond_event", id: "e", response: "maybe" },
    "Office: response must be one of accept, decline, tentative",
  );
});

test("strings are trimmed and count defaults to 10", () => {
  const input = validate({ service: " outlook ", action: "get_message", id: " m1 " });
  assert.equal(input.service, "outlook");
  assert.equal(input.id, "m1");
  assert.equal(input.count, 10);
  assert.equal(input.replyAll, false);
});

test("a date-time without an offset is accepted, and end is not compared then", () => {
  const input = validate({
    service: "calendar",
    action: "create_event",
    subject: "s",
    start: "2026-05-04T10:00",
    end: "2026-05-04T09:00:00Z",
  });
  assert.equal(input.start, "2026-05-04T10:00");
});

const get = { service: "outlook", action: "get_message" };

test("dot segments are refused for segment parameters and path", () => {
  fails({ ...get, id: ".." }, "Office: id must not be . or ..");
  fails(
    { service: "outlook", action: "list_messages", folder: "." },
    "Office: folder must not be . or ..",
  );
});

test("attachmentId is required and must not be a dot segment", () => {
  fails(
    { service: "outlook", action: "list_attachments" },
    "Office: outlook.list_attachments requires id",
  );
  fails(
    { service: "outlook", action: "download_attachment", id: "m" },
    "Office: outlook.download_attachment requires attachmentId",
  );
  fails(
    { service: "outlook", action: "download_attachment", id: "m", attachmentId: ".." },
    "Office: attachmentId must not be . or ..",
  );
});

test("saveTo is a relative path without . or .. segments", () => {
  const download = {
    service: "outlook",
    action: "download_attachment",
    id: "m",
    attachmentId: "a",
  };
  for (const saveTo of ["/abs", "\\abs", "C:x", "a/../b", "a\\..\\b", "."]) {
    fails(
      { ...download, saveTo },
      "Office: saveTo must be a relative path without . or .. segments",
    );
  }
  for (const saveTo of ["docs/", "a b.pdf", "x/y.pdf"]) {
    assert.equal(validate({ ...download, saveTo }).saveTo, saveTo);
  }
  const sp = { service: "sharepoint", action: "download_file", id: "i1" };
  fails(
    { ...sp, saveTo: "/abs" },
    "Office: saveTo must be a relative path without . or .. segments",
  );
  assert.equal(validate({ ...sp, saveTo: "docs/" }).saveTo, "docs/");
  for (const saveTo of ["a.txt:stream", "a\nb", "a\u0000b", "x/y\tz"]) {
    fails({ ...sp, saveTo }, "Office: saveTo must not contain : or control characters");
  }
});

test("saveTo is trimmed before the check and use", () => {
  const input = validate({
    service: "outlook",
    action: "download_attachment",
    id: "m",
    attachmentId: "a",
    saveTo: "  docs/  ",
  });
  assert.equal(input.saveTo, "docs/");
  fails(
    {
      service: "outlook",
      action: "download_attachment",
      id: "m",
      attachmentId: "a",
      saveTo: " /abs ",
    },
    "Office: saveTo must be a relative path without . or .. segments",
  );
});

test("saveTo is ignored by actions that do not use it, in registration order", () => {
  const input = validate({ ...get, id: "m", query: "q", saveTo: "/abs", attachmentId: "a" });
  assert.deepEqual(input.ignored, ["attachmentId", "query", "saveTo"]);
  assert.equal(input.saveTo, undefined);
});

test("path: no . or .. segments, and upload_file needs a file name", () => {
  const list = { service: "sharepoint", action: "list_files" };
  fails({ ...list, path: "a/../b" }, "Office: path must not contain . or .. segments");
  fails({ ...list, path: "./a" }, "Office: path must not contain . or .. segments");
  assert.equal(validate({ ...list, path: "/" }).path, "/");
  fails(
    { service: "sharepoint", action: "upload_file", path: " / ", content: "x" },
    "Office: path must name a file",
  );
});

test("count, start, end and response are checked only for actions that use them", () => {
  const input = validate({ ...get, id: "m", count: 99, start: "x", end: "y", response: "maybe" });
  assert.equal(input.count, 10);
  assert.deepEqual(input.ignored, ["count", "start", "end", "response"]);
  fails(
    { service: "outlook", action: "list_messages", count: 1.5 },
    "Office: count must be an integer from 1 to 50",
  );
  fails(
    { service: "outlook", action: "list_messages", count: 0 },
    "Office: count must be an integer from 1 to 50",
  );
});

test("impossible dates are refused", () => {
  const create = {
    service: "calendar",
    action: "create_event",
    subject: "s",
    end: "2026-03-01T10:00:00Z",
  };
  fails(
    { ...create, start: "2026-02-30T10:00:00Z" },
    "Office: start must be an ISO 8601 date-time",
  );
  fails(
    { ...create, start: "2026-02-28T24:00:00Z" },
    "Office: start must be an ISO 8601 date-time",
  );
  fails(
    { ...create, start: "2026-02-28T10:00:00Z", end: "2026-13-01T10:00:00Z" },
    "Office: end must be an ISO 8601 date-time",
  );
  assert.equal(validate({ ...create, start: "2026-02-28T10:00:00.123+02:00" }).service, "calendar");
});

test("update_event needs one of its fields, and timeZone alone is not one", () => {
  const message =
    "Office: calendar.update_event requires at least one of subject, start, end, attendees, body, location";
  fails({ service: "calendar", action: "update_event", id: "e" }, message);
  fails(
    { service: "calendar", action: "update_event", id: "e", timeZone: "UTC", subject: " " },
    message,
  );
  assert.equal(
    validate({ service: "calendar", action: "update_event", id: "e", body: "b" }).body,
    "b",
  );
});

test("ignored parameters are listed in registration order", () => {
  const input = validate({
    ...get,
    id: "m",
    content: "c",
    path: "p",
    query: "q",
    replyAll: true,
    to: ["a"],
  });
  assert.deepEqual(input.ignored, ["query", "to", "replyAll", "path", "content"]);
});

test("offsets above 23:59 are not date-times", () => {
  for (const start of [
    "2026-01-01T10:00+99:99",
    "2026-01-01T10:00+24:00",
    "2026-01-01T10:00-00:60",
  ]) {
    fails(
      { service: "calendar", action: "list_events", start },
      "Office: start must be an ISO 8601 date-time",
    );
  }
  assert.doesNotThrow(() =>
    validate({
      service: "calendar",
      action: "list_events",
      start: "2026-01-01T10:00-23:59",
    } as never),
  );
});

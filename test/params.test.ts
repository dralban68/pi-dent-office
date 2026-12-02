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
    "Office: outlook has no action list_events; use one of list_messages, get_message, send_message, reply_message",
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
  fails(
    { service: "sharepoint", action: "list_files" },
    "Office: sharepoint.list_files requires siteId or driveId",
  );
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

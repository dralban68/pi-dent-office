/** Calendar actions (specs/office.md#calendar). */

import {
  bodyText,
  collection,
  field,
  people,
  person,
  recipients,
  seg,
  writeOutput,
  type ActionOutput,
  type Graph,
  type Item,
} from "./graph.ts";
import { OfficeError } from "./http.ts";
import { hasZone, type Input } from "./params.ts";

const UTC = { Prefer: 'outlook.timezone="UTC"' };
const WEEK_MS = 7 * 24 * 60 * 60 * 1000;
const RESPONSE_PATHS = { accept: "accept", decline: "decline", tentative: "tentativelyAccept" };
const SELECT =
  "id,subject,start,end,location,organizer,isOnlineMeeting,onlineMeeting,responseStatus";

/** A UTC date-time; one without an offset counts as UTC. */
function utc(value: string): Date {
  return new Date(hasZone(value) ? value : `${value}Z`);
}

/** specs/office.md#calendar: a `dateTimeTimeZone`; a value with an offset is sent in UTC. */
function zoned(value: string, timeZone: string): { dateTime: string; timeZone: string } {
  if (!hasZone(value)) return { dateTime: value, timeZone };
  return { dateTime: utc(value).toISOString().replace(/Z$/, ""), timeZone: "UTC" };
}

function when(source: unknown, key: string): string {
  const dateTime = field(source, `${key}.dateTime`);
  const zone = field(source, `${key}.timeZone`);
  return dateTime === "" ? "" : `${dateTime} ${zone}`.trim();
}

function event(source: Record<string, unknown>): Item {
  return {
    id: field(source, "id"),
    subject: field(source, "subject"),
    start: when(source, "start"),
    end: when(source, "end"),
    location: field(source, "location.displayName"),
    organizer: person(source.organizer),
    response: field(source, "responseStatus.response"),
    join: field(source, "onlineMeeting.joinUrl"),
  };
}

/** The fields of `create_event` and `update_event` that are given. */
function eventFields(input: Input): Record<string, unknown> {
  const timeZone = input.timeZone ?? "UTC";
  const fields: Record<string, unknown> = {};
  if (input.subject !== undefined) fields.subject = input.subject;
  if (input.start !== undefined) fields.start = zoned(input.start, timeZone);
  if (input.end !== undefined) fields.end = zoned(input.end, timeZone);
  if (input.location !== undefined) fields.location = { displayName: input.location };
  if (input.body !== undefined) fields.body = { contentType: "Text", content: input.body };
  if (input.attendees !== undefined && input.attendees.length > 0) {
    fields.attendees = recipients(input.attendees).map((item) => ({ ...item, type: "required" }));
  }
  return fields;
}

export async function runCalendar(
  input: Input,
  graph: Graph,
  now: () => number,
): Promise<ActionOutput> {
  const id = seg(input.id ?? "");
  switch (input.action) {
    case "list_events": {
      const start = input.start === undefined ? new Date(now()) : utc(input.start);
      const end = input.end === undefined ? new Date(start.getTime() + WEEK_MS) : utc(input.end);
      const body = await graph.call({
        method: "GET",
        path: "/me/calendarView",
        query: {
          startDateTime: start.toISOString(),
          endDateTime: end.toISOString(),
          $top: String(input.count),
          $orderby: "start/dateTime",
          $select: SELECT,
        },
        headers: UTC,
      });
      const { values, more } = collection(body);
      return { kind: "list", items: values.map((value) => event(value)), more };
    }
    case "get_event": {
      const body = await graph.call({
        method: "GET",
        path: `/me/events/${id}`,
        query: { $select: `${SELECT},attendees,webLink,body` },
        headers: { ...UTC, Prefer: `${UTC.Prefer}, outlook.body-content-type="text"` },
      });
      const item = {
        ...event(body),
        attendees: people(body.attendees),
        link: field(body, "webLink"),
      };
      return { kind: "item", items: [item], more: false, body: bodyText(body.body) };
    }
    case "create_event": {
      const json = eventFields(input);
      if (input.online) {
        json.isOnlineMeeting = true;
        json.onlineMeetingProvider = "teamsForBusiness";
      }
      return writeOutput(await graph.call({ method: "POST", path: "/me/events", json }));
    }
    case "update_event": {
      const json = eventFields(input);
      if (Object.keys(json).length === 0) {
        throw new OfficeError(
          "Office: calendar.update_event requires at least one field to change",
        );
      }
      return writeOutput(await graph.call({ method: "PATCH", path: `/me/events/${id}`, json }));
    }
    case "delete_event":
      await graph.call({ method: "DELETE", path: `/me/events/${id}` });
      return writeOutput({});
    default: {
      const response =
        input.response === "accept" || input.response === "decline" ? input.response : "tentative";
      const json: Record<string, unknown> = { sendResponse: true };
      if (input.body !== undefined) json.comment = input.body;
      await graph.call({
        method: "POST",
        path: `/me/events/${id}/${RESPONSE_PATHS[response]}`,
        json,
      });
      return writeOutput({});
    }
  }
}

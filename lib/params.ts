/** Parameters and their validation (specs/office.md#registration, specs/office.md#validation). */

import { isAccountKind, type AccountKind } from "./config.ts";
import { OfficeError } from "./http.ts";

export const SERVICES = ["outlook", "calendar", "teams", "sharepoint"] as const;
export type Service = (typeof SERVICES)[number];

export const ACTIONS = {
  outlook: [
    "list_messages",
    "get_message",
    "send_message",
    "reply_message",
    "create_draft",
    "create_reply_draft",
    "send_draft",
    "list_attachments",
    "download_attachment",
  ],
  calendar: [
    "list_events",
    "get_event",
    "create_event",
    "update_event",
    "delete_event",
    "respond_event",
  ],
  teams: [
    "list_teams",
    "list_channels",
    "list_channel_messages",
    "send_channel_message",
    "list_chats",
    "list_chat_messages",
    "send_chat_message",
  ],
  sharepoint: ["search", "list_sites", "list_files", "read_file", "upload_file", "download_file"],
} as const satisfies Record<Service, readonly string[]>;

export const ALL_ACTIONS: readonly string[] = [...new Set(Object.values(ACTIONS).flat())];
export const RESPONSES = ["accept", "decline", "tentative"] as const;
export const DEFAULT_COUNT = 10;
export const MAX_COUNT = 50;

/** Every parameter an action uses, the required ones first (specs/office.md#actions). */
const USES: Readonly<
  Record<string, { readonly requires: readonly string[]; readonly uses: readonly string[] }>
> = {
  "outlook.list_messages": { requires: [], uses: ["folder", "query", "count"] },
  "outlook.get_message": { requires: ["id"], uses: [] },
  "outlook.send_message": { requires: ["to", "subject", "body"], uses: ["cc"] },
  "outlook.reply_message": { requires: ["id", "body"], uses: ["replyAll"] },
  "outlook.create_draft": { requires: ["subject", "body"], uses: ["to", "cc"] },
  "outlook.create_reply_draft": { requires: ["id", "body"], uses: ["replyAll"] },
  "outlook.send_draft": { requires: ["id"], uses: [] },
  "outlook.list_attachments": { requires: ["id"], uses: ["count"] },
  "outlook.download_attachment": {
    requires: ["id", "attachmentId"],
    uses: ["saveTo"],
  },
  "calendar.list_events": { requires: [], uses: ["start", "end", "count"] },
  "calendar.get_event": { requires: ["id"], uses: [] },
  "calendar.create_event": {
    requires: ["subject", "start", "end"],
    uses: ["timeZone", "attendees", "body", "location", "online"],
  },
  "calendar.update_event": {
    requires: ["id"],
    uses: ["subject", "start", "end", "timeZone", "attendees", "body", "location"],
  },
  "calendar.delete_event": { requires: ["id"], uses: [] },
  "calendar.respond_event": { requires: ["id", "response"], uses: ["body"] },
  "teams.list_teams": { requires: [], uses: ["count"] },
  "teams.list_channels": { requires: ["teamId"], uses: [] },
  "teams.list_channel_messages": { requires: ["teamId", "channelId"], uses: ["count"] },
  "teams.send_channel_message": { requires: ["teamId", "channelId", "body"], uses: [] },
  "teams.list_chats": { requires: [], uses: ["count"] },
  "teams.list_chat_messages": { requires: ["chatId"], uses: ["count"] },
  "teams.send_chat_message": { requires: ["chatId", "body"], uses: [] },
  "sharepoint.search": { requires: ["query"], uses: ["count"] },
  "sharepoint.list_sites": { requires: [], uses: ["query", "count"] },
  "sharepoint.list_files": { requires: [], uses: ["driveId", "siteId", "path", "count"] },
  "sharepoint.read_file": { requires: ["id"], uses: ["driveId", "siteId"] },
  "sharepoint.upload_file": { requires: ["path", "content"], uses: ["driveId", "siteId"] },
  "sharepoint.download_file": {
    requires: ["id"],
    uses: ["driveId", "siteId", "saveTo"],
  },
};

/** The fields whose change `update_event` needs at least one of. */
const EVENT_FIELDS = ["subject", "start", "end", "attendees", "body", "location"];

/** specs/office.md#account-choice: what a personal Microsoft account cannot do. */
const WORK_ONLY = new Set(["teams.*", "sharepoint.search", "sharepoint.list_sites"]);

export function workOnly(service: string, action: string): boolean {
  return WORK_ONLY.has(`${service}.*`) || WORK_ONLY.has(`${service}.${action}`);
}

/** The parameters in schema order, `service`, `action` and `account` excepted. */
export const PARAMETERS = [
  "id",
  "attachmentId",
  "query",
  "folder",
  "count",
  "to",
  "cc",
  "subject",
  "body",
  "replyAll",
  "start",
  "end",
  "timeZone",
  "attendees",
  "location",
  "online",
  "response",
  "teamId",
  "channelId",
  "chatId",
  "siteId",
  "driveId",
  "path",
  "content",
  "saveTo",
] as const;

export interface OfficeParams {
  readonly service: string;
  readonly account?: string | undefined;
  readonly action: string;
  readonly id?: string | undefined;
  readonly attachmentId?: string | undefined;
  readonly query?: string | undefined;
  readonly folder?: string | undefined;
  readonly count?: number | undefined;
  readonly to?: readonly string[] | undefined;
  readonly cc?: readonly string[] | undefined;
  readonly subject?: string | undefined;
  readonly body?: string | undefined;
  readonly replyAll?: boolean | undefined;
  readonly start?: string | undefined;
  readonly end?: string | undefined;
  readonly timeZone?: string | undefined;
  readonly attendees?: readonly string[] | undefined;
  readonly location?: string | undefined;
  readonly online?: boolean | undefined;
  readonly response?: string | undefined;
  readonly teamId?: string | undefined;
  readonly channelId?: string | undefined;
  readonly chatId?: string | undefined;
  readonly siteId?: string | undefined;
  readonly driveId?: string | undefined;
  readonly path?: string | undefined;
  readonly content?: string | undefined;
  readonly saveTo?: string | undefined;
}

const STRING_KEYS = [
  "id",
  "attachmentId",
  "query",
  "folder",
  "subject",
  "body",
  "start",
  "end",
  "timeZone",
  "location",
  "response",
  "teamId",
  "channelId",
  "chatId",
  "siteId",
  "driveId",
  "path",
  "content",
  "saveTo",
] as const;
type StringKey = (typeof STRING_KEYS)[number];
const ARRAY_KEYS = ["to", "cc", "attendees"] as const;
type ArrayKey = (typeof ARRAY_KEYS)[number];
/** Parameters that name a Graph path segment, so `.` and `..` would move the request. */
const SEGMENT_KEYS = [
  "id",
  "attachmentId",
  "folder",
  "teamId",
  "channelId",
  "chatId",
  "siteId",
  "driveId",
] as const;

/** The parameters after validation: strings trimmed, empty ones absent, `count` defaulted. */
export type Input = Readonly<Partial<Record<StringKey, string>>> &
  Readonly<Partial<Record<ArrayKey, readonly string[]>>> & {
    readonly service: Service;
    readonly action: string;
    readonly account?: AccountKind;
    readonly count: number;
    readonly replyAll: boolean;
    readonly online: boolean;
    /** Given parameters the action does not use, in schema order. */
    readonly ignored: readonly string[];
  };

export function isService(value: unknown): value is Service {
  return typeof value === "string" && SERVICES.some((service) => service === value);
}

function trimmed(value: unknown): string | undefined {
  if (typeof value !== "string") return undefined;
  const text = value.trim();
  return text === "" ? undefined : text;
}

/** ISO 8601 date-time: a date, `T`, a time, an optional offset. */
const DATE_TIME =
  /^(?<y>\d{4})-(?<mo>\d{2})-(?<d>\d{2})T(?<h>\d{2}):(?<mi>\d{2})(?::(?<s>\d{2})(?:\.\d+)?)?(?<zone>Z|[+-]\d{2}:\d{2})?$/;

export function hasZone(value: string): boolean {
  return DATE_TIME.exec(value)?.groups?.zone !== undefined;
}

/** A real calendar date and time: the components survive a round trip through `Date`. */
function isDateTime(value: string): boolean {
  const groups = DATE_TIME.exec(value)?.groups;
  if (groups === undefined) return false;
  const zone = groups.zone;
  if (zone !== undefined && zone !== "Z") {
    if (Number(zone.slice(1, 3)) > 23 || Number(zone.slice(4, 6)) > 59) return false;
  }
  const [y, mo, d, h, mi, sec] = [groups.y, groups.mo, groups.d, groups.h, groups.mi, groups.s].map(
    (part) => Number(part ?? "0"),
  );
  const date = new Date(Date.UTC(y ?? 0, (mo ?? 1) - 1, d ?? 0, h ?? 0, mi ?? 0, sec ?? 0));
  return (
    date.getUTCFullYear() === y &&
    date.getUTCMonth() === (mo ?? 1) - 1 &&
    date.getUTCDate() === d &&
    date.getUTCHours() === h &&
    date.getUTCMinutes() === mi &&
    date.getUTCSeconds() === sec
  );
}

function isDotSegment(value: string): boolean {
  return value === "." || value === "..";
}

function given(params: OfficeParams): Set<string> {
  const out = new Set<string>();
  for (const key of PARAMETERS) {
    const value = params[key];
    if (value === undefined) continue;
    if (typeof value === "string" && (key === "content" ? value === "" : value.trim() === "")) {
      continue;
    }
    if (Array.isArray(value) && value.every((item) => trimmed(item) === undefined)) continue;
    out.add(key);
  }
  return out;
}

/** specs/office.md#validation; the first failing check is the error. */
export function validate(params: OfficeParams): Input {
  const service = trimmed(params.service);
  if (!isService(service)) {
    throw new OfficeError(`Office: service must be one of ${SERVICES.join(", ")}`);
  }
  const action = trimmed(params.action) ?? "";
  const actions: readonly string[] = ACTIONS[service];
  if (!actions.includes(action)) {
    throw new OfficeError(
      `Office: ${service} has no action ${action}; use one of ${actions.join(", ")}`,
    );
  }
  const account = trimmed(params.account);
  if (account !== undefined && !isAccountKind(account)) {
    throw new OfficeError("Office: account must be one of work, personal");
  }
  const table = USES[`${service}.${action}`] ?? { requires: [], uses: [] };
  const present = given(params);
  for (const name of table.requires) {
    if (!present.has(name)) throw new OfficeError(`Office: ${service}.${action} requires ${name}`);
  }
  const used = new Set([...table.requires, ...table.uses]);
  const uses = (name: string): boolean => used.has(name) && present.has(name);

  const strings: Partial<Record<StringKey, string>> = {};
  for (const key of STRING_KEYS) {
    if (!uses(key)) continue;
    // `content` is file text: kept as given.
    const value = key === "content" ? params.content : trimmed(params[key]);
    if (value !== undefined) strings[key] = value;
  }
  const arrays: Partial<Record<ArrayKey, readonly string[]>> = {};
  for (const key of ARRAY_KEYS) {
    const value = params[key];
    if (uses(key) && Array.isArray(value)) {
      arrays[key] = value.map((item) => trimmed(item)).filter((item) => item !== undefined);
    }
  }
  for (const key of SEGMENT_KEYS) {
    const value = strings[key];
    if (value !== undefined && isDotSegment(value)) {
      throw new OfficeError(`Office: ${key} must not be . or ..`);
    }
  }
  if (strings.path !== undefined) {
    const segments = strings.path.split("/").filter((part) => part !== "");
    if (segments.some((part) => isDotSegment(part))) {
      throw new OfficeError("Office: path must not contain . or .. segments");
    }
    if (action === "upload_file" && segments.length === 0) {
      throw new OfficeError("Office: path must name a file");
    }
  }
  if (strings.saveTo !== undefined) {
    const saveTo = strings.saveTo;
    const segments = saveTo.split(/[/\\]/);
    if (/^([A-Za-z]:|[/\\])/.test(saveTo) || segments.some((part) => isDotSegment(part))) {
      throw new OfficeError("Office: saveTo must be a relative path without . or .. segments");
    }
    if (/[:\p{Cc}]/u.test(saveTo)) {
      throw new OfficeError("Office: saveTo must not contain : or control characters");
    }
  }
  const count = uses("count") ? params.count : undefined;
  if (count !== undefined && (!Number.isInteger(count) || count < 1 || count > MAX_COUNT)) {
    throw new OfficeError(`Office: count must be an integer from 1 to ${MAX_COUNT}`);
  }
  for (const key of ["start", "end"] as const) {
    const value = strings[key];
    if (value !== undefined && !isDateTime(value)) {
      throw new OfficeError(`Office: ${key} must be an ISO 8601 date-time`);
    }
  }
  const { start, end } = strings;
  if (
    start !== undefined &&
    end !== undefined &&
    hasZone(start) &&
    hasZone(end) &&
    Date.parse(end) <= Date.parse(start)
  ) {
    throw new OfficeError("Office: end must be after start");
  }
  const response = strings.response;
  if (response !== undefined && !RESPONSES.some((value) => value === response)) {
    throw new OfficeError(`Office: response must be one of ${RESPONSES.join(", ")}`);
  }
  if (action === "update_event" && !EVENT_FIELDS.some((name) => uses(name))) {
    throw new OfficeError(
      `Office: calendar.update_event requires at least one of ${EVENT_FIELDS.join(", ")}`,
    );
  }
  return {
    ...strings,
    ...arrays,
    service,
    action,
    ...(account === undefined ? {} : { account }),
    count: count ?? DEFAULT_COUNT,
    replyAll: uses("replyAll") && params.replyAll === true,
    online: uses("online") && params.online === true,
    ignored: PARAMETERS.filter((name) => present.has(name) && !used.has(name)),
  };
}

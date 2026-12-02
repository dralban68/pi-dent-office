/** Parameters and their validation (specs/office.md#registration, specs/office.md#validation). */

import { isAccountKind, type AccountKind } from "./config.ts";
import { OfficeError } from "./http.ts";

export const SERVICES = ["outlook", "calendar", "teams", "sharepoint"] as const;
export type Service = (typeof SERVICES)[number];

export const ACTIONS = {
  outlook: ["list_messages", "get_message", "send_message", "reply_message"],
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
  sharepoint: ["search", "list_sites", "list_files", "read_file", "upload_file"],
} as const satisfies Record<Service, readonly string[]>;

export const ALL_ACTIONS: readonly string[] = [...new Set(Object.values(ACTIONS).flat())];
export const RESPONSES = ["accept", "decline", "tentative"] as const;
export const DEFAULT_COUNT = 10;
export const MAX_COUNT = 50;

/** A required parameter, or a pair of which one is required. */
type Requirement = string | readonly [string, string];

const REQUIRES: Readonly<Record<string, readonly Requirement[]>> = {
  "outlook.get_message": ["id"],
  "outlook.send_message": ["to", "subject", "body"],
  "outlook.reply_message": ["id", "body"],
  "calendar.get_event": ["id"],
  "calendar.create_event": ["subject", "start", "end"],
  "calendar.update_event": ["id"],
  "calendar.delete_event": ["id"],
  "calendar.respond_event": ["id", "response"],
  "teams.list_channels": ["teamId"],
  "teams.list_channel_messages": ["teamId", "channelId"],
  "teams.send_channel_message": ["teamId", "channelId", "body"],
  "teams.list_chat_messages": ["chatId"],
  "teams.send_chat_message": ["chatId", "body"],
  "sharepoint.search": ["query"],
  "sharepoint.read_file": ["id"],
  "sharepoint.upload_file": ["path", "content"],
};

/** specs/office.md#account-choice: what a personal Microsoft account cannot do. */
const WORK_ONLY = new Set(["teams.*", "sharepoint.search", "sharepoint.list_sites"]);

export function workOnly(service: string, action: string): boolean {
  return WORK_ONLY.has(`${service}.*`) || WORK_ONLY.has(`${service}.${action}`);
}

export interface OfficeParams {
  readonly service: string;
  readonly account?: string | undefined;
  readonly action: string;
  readonly id?: string | undefined;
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
}

const STRING_KEYS = [
  "id",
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
] as const;
type StringKey = (typeof STRING_KEYS)[number];
const ARRAY_KEYS = ["to", "cc", "attendees"] as const;
type ArrayKey = (typeof ARRAY_KEYS)[number];

/** The parameters after validation: strings trimmed, empty ones absent, `count` defaulted. */
export type Input = Readonly<Partial<Record<StringKey, string>>> &
  Readonly<Partial<Record<ArrayKey, readonly string[]>>> & {
    readonly service: Service;
    readonly action: string;
    readonly account?: AccountKind;
    readonly count: number;
    readonly replyAll: boolean;
    readonly online: boolean;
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
const DATE_TIME = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}(?::\d{2}(?:\.\d+)?)?(?<zone>Z|[+-]\d{2}:\d{2})?$/;

export function hasZone(value: string): boolean {
  return DATE_TIME.exec(value)?.groups?.zone !== undefined;
}

function isDateTime(value: string): boolean {
  return DATE_TIME.test(value) && !Number.isNaN(Date.parse(hasZone(value) ? value : `${value}Z`));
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
  const strings: Partial<Record<StringKey, string>> = {};
  for (const key of STRING_KEYS) {
    // `content` is file text: kept as given, absent only when empty.
    const value = key === "content" ? params.content : trimmed(params[key]);
    if (value !== undefined && value !== "") strings[key] = value;
  }
  const arrays: Partial<Record<ArrayKey, readonly string[]>> = {};
  for (const key of ARRAY_KEYS) {
    const value = params[key];
    if (Array.isArray(value)) {
      arrays[key] = value.map((item) => trimmed(item)).filter((item) => item !== undefined);
    }
  }
  const given = new Set<string>([
    ...Object.keys(strings),
    ...Object.entries(arrays)
      .filter(([, value]) => value.length > 0)
      .map(([key]) => key),
  ]);
  const present = (key: string): boolean => given.has(key);
  for (const requirement of REQUIRES[`${service}.${action}`] ?? []) {
    const ok = typeof requirement === "string" ? present(requirement) : requirement.some(present);
    if (!ok) {
      const name = typeof requirement === "string" ? requirement : requirement.join(" or ");
      throw new OfficeError(`Office: ${service}.${action} requires ${name}`);
    }
  }
  const count = params.count ?? DEFAULT_COUNT;
  if (!Number.isInteger(count) || count < 1 || count > MAX_COUNT) {
    throw new OfficeError(`Office: count must be an integer from 1 to ${MAX_COUNT}`);
  }
  for (const key of ["start", "end"] as const) {
    const value = strings[key];
    if (typeof value === "string" && !isDateTime(value)) {
      throw new OfficeError(`Office: ${key} must be an ISO 8601 date-time`);
    }
  }
  const { start, end } = strings;
  if (
    typeof start === "string" &&
    typeof end === "string" &&
    hasZone(start) &&
    hasZone(end) &&
    Date.parse(end) <= Date.parse(start)
  ) {
    throw new OfficeError("Office: end must be after start");
  }
  const response = strings.response;
  if (action === "respond_event" && !RESPONSES.some((value) => value === response)) {
    throw new OfficeError(`Office: response must be one of ${RESPONSES.join(", ")}`);
  }
  return {
    ...strings,
    ...arrays,
    service,
    action,
    ...(account === undefined ? {} : { account }),
    count,
    replyAll: params.replyAll === true,
    online: params.online === true,
  };
}

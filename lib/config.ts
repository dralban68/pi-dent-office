/**
 * The configuration of pi-dent-office (specs/office.md#configuration): the root key `office` of
 * pi-dent's layered `pi-dent.conf`, read as pi-dent-agent `specs/config-file.md` specifies. A layer
 * whose read or parse fails is dropped without a diagnostic from this extension: pi-dent reports it.
 *
 * The layer reader (parsing, substitution, merge, attribution) is copied from pi-dent-web-search
 * `lib/config.ts`, MIT licensed, same copyright holder.
 */

import { readFileSync } from "node:fs";
import { homedir } from "node:os";
import { join, resolve } from "node:path";
import { parseTree, type Node, type ParseError } from "jsonc-parser";

const ROOT_KEY = "office";

export type Environment = Readonly<Record<string, string | undefined>>;

export interface ConfigLayer {
  readonly path: string;
  readonly root: Readonly<Record<string, unknown>>;
}

export const DEFAULT_CLIENT_ID = "14d82eec-204b-4c2f-b7e8-296a70dab67e";
export const DEFAULT_TENANT = "organizations";
export const PERSONAL_TENANT = "consumers";
export const ACCOUNT_KINDS = ["work", "personal"] as const;
export type AccountKind = (typeof ACCOUNT_KINDS)[number];

/** The scopes of a work or school account. */
export const DEFAULT_SCOPES: readonly string[] = [
  "User.Read",
  "Mail.ReadWrite",
  "Mail.Send",
  "Calendars.ReadWrite",
  "Chat.ReadWrite",
  "ChannelMessage.Send",
  "Team.ReadBasic.All",
  "Channel.ReadBasic.All",
  "Files.ReadWrite.All",
  "Sites.ReadWrite.All",
];
/** The scopes of a personal Microsoft account, which has no Teams or SharePoint. */
export const DEFAULT_PERSONAL_SCOPES: readonly string[] = [
  "User.Read",
  "Mail.ReadWrite",
  "Mail.Send",
  "Calendars.ReadWrite",
  "Files.ReadWrite.All",
];
const ALWAYS_SCOPES = ["offline_access", "openid", "profile"];

/** How one account kind signs in. */
export interface Profile {
  readonly kind: AccountKind;
  readonly clientId: string;
  readonly tenant: string;
  /** The scopes sent, `offline_access`, `openid` and `profile` included, each once. */
  readonly scopes: readonly string[];
}

export interface OfficeConfig {
  readonly work: Profile;
  readonly personal: Profile;
  readonly defaultAccount?: AccountKind;
  /** Whether writes ask the user first (`office.confirmWrites`). */
  readonly confirmWrites: boolean;
  /** Complete diagnostic texts, each starting `pi-dent-office: `. */
  readonly diagnostics: readonly string[];
}

export function isAccountKind(value: unknown): value is AccountKind {
  return ACCOUNT_KINDS.some((kind) => kind === value);
}

export interface ConfigDependencies {
  readonly cwd: string;
  readonly homeDir?: string;
  readonly env?: Environment;
  /** The file's text, or `undefined` when it is missing or cannot be read. */
  readonly readFile?: (path: string) => string | undefined;
}

/**
 * The pi-dent directory (specs/office.md#test-seam): `PI_DENT_DIR`, untrimmed and made absolute
 * against the process working directory, when it has a non-whitespace character, else `<homeDir>/.pi/pi-dent`.
 */
export function piDentDir(env: Environment, homeDir: string): string {
  const set = env.PI_DENT_DIR;
  return set !== undefined && /\S/.test(set) ? resolve(set) : join(homeDir, ".pi", "pi-dent");
}

export function layerPaths(
  cwd: string,
  piDentDirPath: string,
): { global: string; project: string } {
  return {
    global: join(piDentDirPath, "pi-dent.conf"),
    project: join(cwd, ".pi", "pi-dent", "pi-dent.conf"),
  };
}

const ABSENT = Symbol("absent");
const ENV_NAME = /^[A-Za-z_][A-Za-z0-9_]*$/;

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

/** Sets `key` as an own data property, so that `__proto__` stays a key. */
function setOwn(target: Record<string, unknown>, key: string, value: unknown): void {
  Object.defineProperty(target, key, {
    value,
    enumerable: true,
    writable: true,
    configurable: true,
  });
}

function expansion(token: string, cwd: string, env: Environment): string | undefined {
  if (token === "project.root") return cwd;
  if (!token.startsWith("env.")) return undefined;
  const name = token.slice("env.".length);
  return ENV_NAME.test(name) ? env[name] : undefined;
}

/** config-file.md, Section 7: placeholders expanded, or `ABSENT` when one is invalid. */
function substituteString(value: string, cwd: string, env: Environment): string | typeof ABSENT {
  let out = "";
  let index = 0;
  while (index < value.length) {
    if (value.startsWith("$$", index)) {
      out += "$";
      index += 2;
    } else if (value.startsWith("${", index)) {
      const end = value.indexOf("}", index + 2);
      if (end === -1) return ABSENT;
      const replacement = expansion(value.slice(index + 2, end), cwd, env);
      if (replacement === undefined) return ABSENT;
      out += replacement;
      index = end + 1;
    } else {
      out += value.charAt(index);
      index += 1;
    }
  }
  return out;
}

function substitute(value: unknown, cwd: string, env: Environment): unknown {
  if (typeof value === "string") return substituteString(value, cwd, env);
  if (Array.isArray(value)) {
    return value.map((v) => substitute(v, cwd, env)).filter((v) => v !== ABSENT);
  }
  if (isRecord(value)) {
    const out: Record<string, unknown> = {};
    for (const [key, child] of Object.entries(value)) {
      const replaced = substitute(child, cwd, env);
      if (replaced !== ABSENT) setOwn(out, key, replaced);
    }
    return out;
  }
  return value;
}

function nodeValue(node: Node): unknown {
  if (node.type === "object") {
    const out: Record<string, unknown> = {};
    for (const property of node.children ?? []) {
      const [keyNode, valueNode] = property.children ?? [];
      if (keyNode === undefined || valueNode === undefined) continue;
      setOwn(out, String(keyNode.value), nodeValue(valueNode));
    }
    return out;
  }
  if (node.type === "array") return (node.children ?? []).map((child) => nodeValue(child));
  return node.value;
}

/** A layer of a file's text, or `undefined` when config-file.md, Section 2 drops it. */
export function parseLayer(
  path: string,
  text: string,
  cwd: string,
  env: Environment = {},
): ConfigLayer | undefined {
  const errors: ParseError[] = [];
  const tree = parseTree(text, errors, { allowTrailingComma: true });
  if (errors.length > 0 || tree === undefined || tree.type !== "object") return undefined;
  const substituted = substitute(nodeValue(tree), cwd, env);
  return isRecord(substituted) ? { path, root: substituted } : undefined;
}

function declares(root: Readonly<Record<string, unknown>>, path: readonly string[]): boolean {
  let node: unknown = root;
  for (const key of path) {
    if (!isRecord(node) || !Object.hasOwn(node, key)) return false;
    node = node[key];
  }
  return true;
}

function mergeValues(base: unknown, override: unknown): unknown {
  if (!isRecord(base) || !isRecord(override)) return override;
  const out: Record<string, unknown> = {};
  for (const [key, value] of Object.entries(base)) setOwn(out, key, value);
  for (const [key, value] of Object.entries(override)) {
    setOwn(out, key, Object.hasOwn(base, key) ? mergeValues(base[key], value) : value);
  }
  return out;
}

function nonEmpty(value: unknown): string | undefined {
  return typeof value === "string" && value.trim() !== "" ? value.trim() : undefined;
}

function unknownKeys(object: Record<string, unknown>, known: readonly string[]): string[] {
  return Object.keys(object)
    .filter((key) => !known.includes(key))
    .toSorted();
}

const UUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const DOMAIN = /^(?=.{1,253}$)(?:[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?\.)+[a-z]{2,63}$/i;

export function isUuid(value: string): boolean {
  return UUID.test(value);
}

export function isTenant(value: string): boolean {
  return ["common", "organizations"].includes(value) || UUID.test(value) || DOMAIN.test(value);
}

function withAlways(scopes: readonly string[]): string[] {
  return [...new Set([...scopes, ...ALWAYS_SCOPES])];
}

function scopeList(value: unknown): string[] | undefined {
  const items = Array.isArray(value) ? value.map((item) => nonEmpty(item)) : [];
  const valid = items.filter((item): item is string => item !== undefined && !/\s/.test(item));
  return items.length > 0 && valid.length === items.length ? withAlways(valid) : undefined;
}

const TENANT_FORMS = "common, organizations, a UUID or a domain";
const SCOPE_FORM = "a non-empty array of scope names";
const ROOT_KEYS: readonly string[] = ["work", "personal", "defaultAccount", "confirmWrites"];
const WORK_KEYS: readonly string[] = ["clientId", "tenant", "scopes"];
const PERSONAL_KEYS: readonly string[] = ["clientId", "scopes"];
/** Keys of the earlier flat layout and what replaces them. */
const LEGACY_KEYS: readonly (readonly [string, string])[] = [
  ["clientId", "office.work.clientId and office.personal.clientId"],
  ["tenant", "office.work.tenant"],
  ["scopes", "office.work.scopes"],
  ["personalScopes", "office.personal.scopes"],
];
const LEGACY_ENV: readonly (readonly [string, string])[] = [
  [
    "PI_DENT_OFFICE_CLIENT_ID",
    "PI_DENT_OFFICE_WORK_CLIENT_ID and PI_DENT_OFFICE_PERSONAL_CLIENT_ID",
  ],
  ["PI_DENT_OFFICE_TENANT", "PI_DENT_OFFICE_WORK_TENANT"],
];

interface Finding {
  readonly owner: string;
  readonly order: number;
  readonly text: string;
}

interface EnvironmentValues {
  readonly diagnostics: string[];
  readonly workClient: string | undefined;
  readonly workTenant: string | undefined;
  readonly personalClient: string | undefined;
  readonly envAccount: AccountKind | undefined;
}

/** The environment fallbacks and their diagnostics, in the order of the spec. */
function readEnvironment(env: Environment): EnvironmentValues {
  const diagnostics: string[] = [];
  const read = (name: string, valid: (value: string) => boolean, message: string) => {
    const value = nonEmpty(env[name]);
    if (value !== undefined && !valid(value)) {
      diagnostics.push(`pi-dent-office: ${name} must be ${message}`);
      return;
    }
    return value;
  };
  const workClient = read("PI_DENT_OFFICE_WORK_CLIENT_ID", isUuid, "a UUID");
  const workTenant = read("PI_DENT_OFFICE_WORK_TENANT", isTenant, TENANT_FORMS);
  const personalClient = read("PI_DENT_OFFICE_PERSONAL_CLIENT_ID", isUuid, "a UUID");
  const account = read("PI_DENT_OFFICE_ACCOUNT", isAccountKind, "work or personal");
  for (const [name, replacement] of LEGACY_ENV) {
    if (nonEmpty(env[name]) !== undefined) {
      diagnostics.push(`pi-dent-office: ${name} is no longer read; use ${replacement}`);
    }
  }
  return {
    diagnostics,
    workClient,
    workTenant,
    personalClient,
    envAccount: isAccountKind(account) ? account : undefined,
  };
}

function clientOf(value: unknown): string | undefined {
  const text = nonEmpty(value);
  return text !== undefined && isUuid(text) ? text : undefined;
}

function tenantOf(value: unknown): string | undefined {
  const text = nonEmpty(value);
  return text !== undefined && isTenant(text) ? text : undefined;
}

/** The findings' texts, global layer first, each layer's in the order found. */
function sortedTexts(findings: readonly Finding[], layers: readonly ConfigLayer[]): string[] {
  const rank = (path: string): number => layers.findIndex((layer) => layer.path === path);
  return findings
    .toSorted((a, b) => rank(a.owner) - rank(b.owner) || a.order - b.order)
    .map((finding) => finding.text);
}

/** The configuration from the parsed layers and the environment (specs/office.md#configuration). */
export function resolveConfig(
  layers: { readonly global?: ConfigLayer | undefined; readonly project?: ConfigLayer | undefined },
  env: Environment = {},
): OfficeConfig {
  const ordered = [layers.global, layers.project].filter(
    (layer): layer is ConfigLayer => layer !== undefined,
  );
  const ownerOf = (...path: string[]): string =>
    [...ordered].toReversed().find((layer) => declares(layer.root, [ROOT_KEY, ...path]))?.path ??
    "";
  const {
    diagnostics: envDiagnostics,
    workClient,
    workTenant,
    personalClient,
    envAccount,
  } = readEnvironment(env);
  const findings: Finding[] = [];
  let order = 0;
  const found = (owner: string, text: string): void => {
    findings.push({ owner, order, text: `pi-dent-office: ${owner}: ${text}` });
    order += 1;
  };
  let defaultAccount: AccountKind | undefined = envAccount;
  let confirmWrites = false;

  let merged: unknown;
  for (const layer of ordered) {
    if (declares(layer.root, [ROOT_KEY])) merged = mergeValues(merged, layer.root[ROOT_KEY]);
  }
  const settings = isRecord(merged) ? merged : {};
  if (merged !== undefined && !isRecord(merged)) found(ownerOf(), "office must be an object");

  const kindSettings = (kind: AccountKind): Record<string, unknown> => {
    if (!Object.hasOwn(settings, kind)) return {};
    const value = settings[kind];
    if (isRecord(value)) return value;
    found(ownerOf(kind), `office.${kind} must be an object`);
    return {};
  };
  const kindObject = (kind: AccountKind): Record<string, unknown> => {
    const value = settings[kind];
    return isRecord(value) ? value : {};
  };
  const fieldIn =
    (kind: AccountKind, object: Record<string, unknown>) =>
    <T>(key: string, parse: (value: unknown) => T | undefined, form: string, fallback: T): T => {
      if (!Object.hasOwn(object, key)) return fallback;
      const value = parse(object[key]);
      if (value !== undefined) return value;
      found(ownerOf(kind, key), `office.${kind}.${key} must be ${form}`);
      return fallback;
    };
  const workField = fieldIn("work", kindSettings("work"));
  const work: Profile = {
    kind: "work",
    clientId: workField("clientId", clientOf, "a UUID", workClient ?? DEFAULT_CLIENT_ID),
    tenant: workField("tenant", tenantOf, TENANT_FORMS, workTenant ?? DEFAULT_TENANT),
    scopes: workField("scopes", scopeList, SCOPE_FORM, withAlways(DEFAULT_SCOPES)),
  };
  const personalField = fieldIn("personal", kindSettings("personal"));
  const personal: Profile = {
    kind: "personal",
    clientId: personalField("clientId", clientOf, "a UUID", personalClient ?? DEFAULT_CLIENT_ID),
    tenant: PERSONAL_TENANT,
    scopes: personalField("scopes", scopeList, SCOPE_FORM, withAlways(DEFAULT_PERSONAL_SCOPES)),
  };
  if (Object.hasOwn(settings, "defaultAccount")) {
    const value = nonEmpty(settings.defaultAccount);
    if (isAccountKind(value)) defaultAccount = value;
    else found(ownerOf("defaultAccount"), "office.defaultAccount must be work or personal");
  }
  if (Object.hasOwn(settings, "confirmWrites")) {
    if (typeof settings.confirmWrites === "boolean") confirmWrites = settings.confirmWrites;
    else found(ownerOf("confirmWrites"), "office.confirmWrites must be a boolean");
  }
  const legacy = LEGACY_KEYS.filter(([key]) => Object.hasOwn(settings, key));
  const unknown = (path: string[], object: Record<string, unknown>, known: readonly string[]) => {
    const skip = path.length === 0 ? legacy.map(([key]) => key) : [];
    const extra = unknownKeys(object, [...known, ...skip]);
    const label = ["office", ...path].join(".");
    for (const layer of ordered) {
      const owned = extra.filter((key) => ownerOf(...path, key) === layer.path);
      if (owned.length > 0) found(layer.path, `${label} has unknown keys ${owned.join(", ")}`);
    }
  };
  unknown([], settings, ROOT_KEYS);
  for (const [key, replacement] of legacy) {
    found(ownerOf(key), `office.${key} is no longer read; use ${replacement}`);
  }
  unknown(["work"], kindObject("work"), WORK_KEYS);
  unknown(["personal"], kindObject("personal"), PERSONAL_KEYS);

  return {
    work,
    personal,
    ...(defaultAccount === undefined ? {} : { defaultAccount }),
    confirmWrites,
    diagnostics: [...envDiagnostics, ...sortedTexts(findings, ordered)],
  };
}

/** Both layers read, parsed and resolved; called once per extension instance. */
export function loadOfficeConfig(dependencies: ConfigDependencies): OfficeConfig {
  const homeDir = dependencies.homeDir ?? homedir();
  const env = dependencies.env ?? process.env;
  const readFile = dependencies.readFile ?? readText;
  const paths = layerPaths(dependencies.cwd, piDentDir(env, homeDir));
  const layerOf = (path: string): ConfigLayer | undefined => {
    const text = readFile(path);
    return text === undefined ? undefined : parseLayer(path, text, dependencies.cwd, env);
  };
  return resolveConfig({ global: layerOf(paths.global), project: layerOf(paths.project) }, env);
}

function readText(path: string): string | undefined {
  try {
    return readFileSync(path, "utf8");
  } catch {
    // specs/office.md#configuration: a layer that cannot be read is dropped; pi-dent reports it.
    return undefined;
  }
}

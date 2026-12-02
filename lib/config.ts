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
import { join } from "node:path";
import { parseTree, type Node, type ParseError } from "jsonc-parser";

const ROOT_KEY = "office";
const ROOT_KEYS: readonly string[] = ["clientId", "tenant", "scopes"];

export type Environment = Readonly<Record<string, string | undefined>>;

export interface ConfigLayer {
  readonly path: string;
  readonly root: Readonly<Record<string, unknown>>;
}

export const DEFAULT_CLIENT_ID = "14d82eec-204b-4c2f-b7e8-296a70dab67e";
export const DEFAULT_TENANT = "organizations";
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
const ALWAYS_SCOPES = ["offline_access", "openid", "profile"];

export interface OfficeConfig {
  readonly clientId: string;
  readonly tenant: string;
  /** The scopes sent, `offline_access`, `openid` and `profile` included, each once. */
  readonly scopes: readonly string[];
  /** Each is reported as `pi-dent-office: <message>`. */
  readonly diagnostics: readonly string[];
}

export interface ConfigDependencies {
  readonly cwd: string;
  readonly homeDir?: string;
  readonly env?: Environment;
  /** The file's text, or `undefined` when it is missing or cannot be read. */
  readonly readFile?: (path: string) => string | undefined;
}

export function layerPaths(cwd: string, homeDir: string): { global: string; project: string } {
  return {
    global: join(homeDir, ".pi", "pi-dent", "pi-dent.conf"),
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
  return (
    ["common", "organizations", "consumers"].includes(value) ||
    UUID.test(value) ||
    DOMAIN.test(value)
  );
}

function withAlways(scopes: readonly string[]): string[] {
  return [...new Set([...scopes, ...ALWAYS_SCOPES])];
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
  const envClient = nonEmpty(env.PI_DENT_OFFICE_CLIENT_ID);
  const envTenant = nonEmpty(env.PI_DENT_OFFICE_TENANT);
  const diagnostics: string[] = [];
  let clientId = DEFAULT_CLIENT_ID;
  let tenant = DEFAULT_TENANT;
  if (envClient !== undefined) {
    if (isUuid(envClient)) clientId = envClient;
    else diagnostics.push("PI_DENT_OFFICE_CLIENT_ID must be a UUID");
  }
  if (envTenant !== undefined) {
    if (isTenant(envTenant)) tenant = envTenant;
    else
      diagnostics.push(
        "PI_DENT_OFFICE_TENANT must be common, organizations, consumers, a UUID or a domain",
      );
  }
  let merged: unknown;
  for (const layer of ordered) {
    if (declares(layer.root, [ROOT_KEY])) merged = mergeValues(merged, layer.root[ROOT_KEY]);
  }
  const base = { clientId, tenant, scopes: withAlways(DEFAULT_SCOPES) };
  if (merged === undefined) return { ...base, diagnostics };
  if (!isRecord(merged)) {
    return { ...base, diagnostics: [...diagnostics, `${ownerOf()}: office must be an object`] };
  }
  const settings = merged;
  const report = (key: string, message: string): void => {
    diagnostics.push(`${ownerOf(key)}: ${message}`);
  };
  if (Object.hasOwn(settings, "clientId")) {
    const value = nonEmpty(settings.clientId);
    if (value !== undefined && isUuid(value)) clientId = value;
    else report("clientId", "office.clientId must be a UUID");
  }
  if (Object.hasOwn(settings, "tenant")) {
    const value = nonEmpty(settings.tenant);
    if (value !== undefined && isTenant(value)) tenant = value;
    else {
      report(
        "tenant",
        "office.tenant must be common, organizations, consumers, a UUID or a domain",
      );
    }
  }
  let scopes = base.scopes;
  if (Object.hasOwn(settings, "scopes")) {
    const value = settings.scopes;
    const items = Array.isArray(value) ? value.map((item) => nonEmpty(item)) : [];
    const valid = items.filter((item): item is string => item !== undefined && !/\s/.test(item));
    if (items.length > 0 && valid.length === items.length) scopes = withAlways(valid);
    else report("scopes", "office.scopes must be a non-empty array of scope names");
  }
  for (const layer of ordered) {
    const owned = unknownKeys(settings, ROOT_KEYS).filter((key) => ownerOf(key) === layer.path);
    if (owned.length > 0)
      diagnostics.push(`${layer.path}: office has unknown keys ${owned.join(", ")}`);
  }
  return { clientId, tenant, scopes, diagnostics };
}

/** Both layers read, parsed and resolved; called once per extension instance. */
export function loadOfficeConfig(dependencies: ConfigDependencies): OfficeConfig {
  const homeDir = dependencies.homeDir ?? homedir();
  const env = dependencies.env ?? process.env;
  const readFile = dependencies.readFile ?? readText;
  const paths = layerPaths(dependencies.cwd, homeDir);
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

/** The token store (specs/office.md#token-store). */

import { chmodSync, mkdirSync, readFileSync, renameSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";

import { OfficeError, isRecord } from "./http.ts";

export interface Account {
  readonly clientId: string;
  readonly tenant: string;
  readonly username: string;
  readonly accessToken: string;
  readonly refreshToken: string;
  /** Milliseconds since the Unix epoch. */
  readonly expiresAt: number;
}

/** The token store under the pi-dent directory (specs/office.md#token-store). */
export function storePath(piDentDirPath: string): string {
  return join(piDentDirPath, "office", "tokens.json");
}

function isAccount(value: unknown): value is Account {
  return (
    isRecord(value) &&
    typeof value.clientId === "string" &&
    typeof value.tenant === "string" &&
    typeof value.username === "string" &&
    typeof value.accessToken === "string" &&
    typeof value.refreshToken === "string" &&
    typeof value.expiresAt === "number"
  );
}

export interface StoreRead {
  readonly accounts: readonly Account[];
  /** The file exists but cannot be used. */
  readonly unreadable: boolean;
}

export function readStore(path: string): StoreRead {
  let text: string;
  try {
    text = readFileSync(path, "utf8");
  } catch (error) {
    if (isRecord(error) && error.code === "ENOENT") return { accounts: [], unreadable: false };
    return { accounts: [], unreadable: true };
  }
  try {
    const data: unknown = JSON.parse(text);
    if (!isRecord(data) || data.version !== 1 || !Array.isArray(data.accounts)) {
      return { accounts: [], unreadable: true };
    }
    const accounts = data.accounts.filter((item) => isAccount(item));
    // One malformed entry makes the whole file unreadable, its well-formed accounts included.
    if (accounts.length !== data.accounts.length) return { accounts: [], unreadable: true };
    return { accounts, unreadable: false };
  } catch {
    // specs/office.md#token-store: an unparsable file holds no account; the caller reports it.
    return { accounts: [], unreadable: true };
  }
}

/** Writes through a temporary file; a file-system failure is the sign-in error of specs/office.md#sign-in-errors. */
export function writeStore(path: string, accounts: readonly Account[]): void {
  const dir = join(path, "..");
  const temporary = `${path}.${process.pid}.${Date.now()}.tmp`;
  try {
    mkdirSync(dir, { recursive: true, mode: 0o700 });
    chmodSync(dir, 0o700);
    writeFileSync(temporary, `${JSON.stringify({ version: 1, accounts }, null, 2)}\n`, {
      mode: 0o600,
    });
    renameSync(temporary, path);
  } catch (error) {
    try {
      rmSync(temporary, { force: true });
    } catch {
      // The write failure below is the error to report; the leftover cannot be removed either.
    }
    const code = isRecord(error) && typeof error.code === "string" ? error.code : "UNKNOWN";
    throw new OfficeError(`Office: sign-in failed: cannot write the token store: ${code}`);
  }
}

const sameKey =
  (clientId: string, tenant: string) =>
  (account: Account): boolean =>
    account.clientId === clientId && account.tenant === tenant;

export function findAccount(
  accounts: readonly Account[],
  clientId: string,
  tenant: string,
): Account | undefined {
  return accounts.find(sameKey(clientId, tenant));
}

export function withAccount(accounts: readonly Account[], account: Account): Account[] {
  return [...accounts.filter((item) => !sameKey(account.clientId, account.tenant)(item)), account];
}

export function withoutAccount(
  accounts: readonly Account[],
  clientId: string,
  tenant: string,
): Account[] {
  return accounts.filter((item) => !sameKey(clientId, tenant)(item));
}

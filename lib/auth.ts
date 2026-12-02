/** Sign-in (specs/office.md#sign-in): stored tokens, refresh, and the device sign-in. */

import type { AccountKind, OfficeConfig, Profile } from "./config.ts";
import {
  Cancelled,
  OfficeError,
  RequestFailure,
  isOk,
  isRecord,
  jsonOf,
  send,
  type FetchFunction,
} from "./http.ts";
import { cleanLine } from "./text.ts";
import {
  findAccount,
  readStore,
  storePath,
  withAccount,
  withoutAccount,
  writeStore,
  type Account,
} from "./store.ts";

const EXPIRY_MARGIN_MS = 60_000;
const DEFAULT_INTERVAL_S = 5;
const SLOW_DOWN_S = 5;
const DESCRIPTION_CHARS = 300;

export type Sleep = (ms: number, signal: AbortSignal) => Promise<void>;
export type Notify = (message: string, level: "info" | "warning" | "error") => void;

export interface AuthOptions {
  readonly fetch: FetchFunction;
  readonly now: () => number;
  readonly sleep: Sleep;
  readonly homeDir: string;
  readonly config: () => OfficeConfig;
}

/** How a call that needs a device sign-in shows the prompt (specs/office.md#device-sign-in). */
export interface Prompter {
  readonly hasUI: boolean;
  readonly notify: Notify;
  readonly update?: (text: string) => void;
}

interface DeviceSignIn {
  readonly prompt: string;
  readonly done: Promise<Account>;
  readonly controller: AbortController;
}

interface TokenAnswer {
  readonly status: number;
  readonly body: Record<string, unknown>;
}

function authority(tenant: string): string {
  return `https://login.microsoftonline.com/${encodeURIComponent(tenant)}/oauth2/v2.0`;
}

function str(value: unknown): string | undefined {
  return typeof value === "string" && value !== "" ? value : undefined;
}

/** `preferred_username` from an ID token's payload, without verifying it (it came over TLS from the issuer). */
export function usernameOf(idToken: unknown): string | undefined {
  if (typeof idToken !== "string") return undefined;
  const payload = idToken.split(".")[1];
  if (payload === undefined) return undefined;
  try {
    const claims: unknown = JSON.parse(Buffer.from(payload, "base64url").toString("utf8"));
    return isRecord(claims) ? str(claims.preferred_username) : undefined;
  } catch {
    // A malformed ID token has no username; the caller falls back to `unknown`.
    return undefined;
  }
}

function describeError(body: Record<string, unknown>): string {
  const error = str(body.error) ?? "unknown_error";
  const first = str(body.error_description)?.split(/\r?\n/)[0];
  if (first === undefined) return error;
  const line = cleanLine(first);
  return `${error}: ${line.length > DESCRIPTION_CHARS ? `${line.slice(0, DESCRIPTION_CHARS)}…` : line}`;
}

export class Auth {
  readonly #options: AuthOptions;
  readonly #pending = new Map<string, DeviceSignIn>();
  #unreadableReported = false;

  constructor(options: AuthOptions) {
    this.#options = options;
  }

  get storePath(): string {
    return storePath(this.#options.homeDir);
  }

  #accounts(notify: Notify | undefined): readonly Account[] {
    const read = readStore(this.storePath);
    if (read.unreadable && !this.#unreadableReported && notify !== undefined) {
      this.#unreadableReported = true;
      notify(`Office: ignored the unreadable token store ${this.storePath}`, "warning");
    }
    return read.accounts;
  }

  #save(account: Account): void {
    writeStore(this.storePath, withAccount(readStore(this.storePath).accounts, account));
  }

  #remove(clientId: string, tenant: string): void {
    const read = readStore(this.storePath);
    if (findAccount(read.accounts, clientId, tenant) === undefined) return;
    writeStore(this.storePath, withoutAccount(read.accounts, clientId, tenant));
  }

  profile(kind: AccountKind): Profile {
    return this.#options.config()[kind];
  }

  /** The stored account of the kind's client ID and tenant. */
  account(kind: AccountKind, notify?: Notify): Account | undefined {
    const { clientId, tenant } = this.profile(kind);
    return findAccount(this.#accounts(notify), clientId, tenant);
  }

  /** specs/office.md#account-choice: the configured default, else the one signed-in kind, else `work`. */
  defaultKind(notify?: Notify): AccountKind {
    const configured = this.#options.config().defaultAccount;
    if (configured !== undefined) return configured;
    const work = this.account("work", notify) !== undefined;
    const personal = this.account("personal", notify) !== undefined;
    return personal && !work ? "personal" : "work";
  }

  async #post(
    url: string,
    form: Record<string, string>,
    signal?: AbortSignal,
  ): Promise<TokenAnswer> {
    const response = await send(
      this.#options.fetch,
      {
        url,
        method: "POST",
        headers: {
          "Content-Type": "application/x-www-form-urlencoded",
          Accept: "application/json",
        },
        body: new URLSearchParams(form).toString(),
      },
      signal,
    );
    const body = jsonOf(response);
    return { status: response.status, body: isRecord(body) ? body : {} };
  }

  #accountOf(profile: Profile, body: Record<string, unknown>, previous?: Account): Account {
    const { clientId, tenant } = profile;
    const accessToken = str(body.access_token);
    if (accessToken === undefined) throw new OfficeError("Office: sign-in failed: no access token");
    const expiresIn =
      typeof body.expires_in === "number" ? body.expires_in : Number(body.expires_in);
    return {
      clientId,
      tenant,
      username: usernameOf(body.id_token) ?? previous?.username ?? "unknown",
      accessToken,
      refreshToken: str(body.refresh_token) ?? previous?.refreshToken ?? "",
      expiresAt: this.#options.now() + (Number.isFinite(expiresIn) ? expiresIn : 0) * 1000,
    };
  }

  /** Step 2 of specs/office.md#tokens; `undefined` after `invalid_grant`. */
  async #refresh(
    profile: Profile,
    account: Account,
    signal: AbortSignal | undefined,
  ): Promise<Account | undefined> {
    const { clientId, tenant, scopes } = profile;
    const answer = await this.#post(
      `${authority(tenant)}/token`,
      {
        client_id: clientId,
        grant_type: "refresh_token",
        refresh_token: account.refreshToken,
        scope: scopes.join(" "),
      },
      signal,
    ).catch(rethrowSignIn);
    if (isOk(answer.status)) {
      const refreshed = this.#accountOf(profile, answer.body, account);
      this.#save(refreshed);
      return refreshed;
    }
    if (answer.body.error === "invalid_grant") {
      this.#remove(clientId, tenant);
      return undefined;
    }
    throw new OfficeError(`Office: sign-in failed: ${describeError(answer.body)}`);
  }

  /** A valid access token of `kind` (specs/office.md#tokens), signing in through `prompter` when needed. */
  async accessToken(
    kind: AccountKind,
    signal: AbortSignal | undefined,
    prompter: Prompter,
  ): Promise<string> {
    const profile = this.profile(kind);
    const signedIn = await this.#storedOrRefreshed(profile, signal, prompter.notify);
    if (signedIn !== undefined) return signedIn.accessToken;
    const signIn = await this.#deviceSignIn(
      profile,
      signal,
      prompter.hasUI ? prompter.notify : undefined,
    );
    if (!prompter.hasUI) throw new OfficeError(`${signIn.prompt} Then call Office again.`);
    prompter.notify(signIn.prompt, "info");
    prompter.update?.(signIn.prompt);
    return (await waitFor(signIn.done, signal)).accessToken;
  }

  async #storedOrRefreshed(
    profile: Profile,
    signal: AbortSignal | undefined,
    notify: Notify | undefined,
  ): Promise<Account | undefined> {
    const stored = this.account(profile.kind, notify);
    if (stored === undefined) return undefined;
    if (stored.expiresAt - EXPIRY_MARGIN_MS > this.#options.now()) return stored;
    if (stored.refreshToken === "") return undefined;
    return this.#refresh(profile, stored, signal);
  }

  /** `/office login`: signs in to `kind`, showing the prompt through `notify`; the caller reports the outcome. */
  async login(
    kind: AccountKind,
    signal: AbortSignal | undefined,
    notify: Notify,
  ): Promise<Account> {
    const profile = this.profile(kind);
    const signedIn = await this.#storedOrRefreshed(profile, signal, notify);
    if (signedIn !== undefined) return signedIn;
    const signIn = await this.#deviceSignIn(profile, signal);
    notify(signIn.prompt, "info");
    return waitFor(signIn.done, signal);
  }

  /** `/office logout`: stops a running device sign-in of `kind` and removes its account. */
  logout(kind: AccountKind): void {
    const { clientId, tenant } = this.profile(kind);
    const key = `${clientId}|${tenant}`;
    this.#pending.get(key)?.controller.abort();
    this.#pending.delete(key);
    this.#remove(clientId, tenant);
  }

  /**
   * The running device sign-in of the profile's client ID and tenant, started when none runs.
   * `notify`, when given, also learns the outcome: the starter may have stopped waiting.
   */
  async #deviceSignIn(
    profile: Profile,
    signal: AbortSignal | undefined,
    notify?: Notify,
  ): Promise<DeviceSignIn> {
    const { clientId, tenant, scopes } = profile;
    const key = `${clientId}|${tenant}`;
    const running = this.#pending.get(key);
    if (running !== undefined) return running;
    const answer = await this.#post(
      `${authority(tenant)}/devicecode`,
      { client_id: clientId, scope: scopes.join(" ") },
      signal,
    ).catch(rethrowSignIn);
    const deviceCode = str(answer.body.device_code);
    const userCode = str(answer.body.user_code);
    const uri = str(answer.body.verification_uri);
    if (
      !isOk(answer.status) ||
      deviceCode === undefined ||
      userCode === undefined ||
      uri === undefined
    ) {
      const reason = isOk(answer.status)
        ? "the code response is incomplete"
        : `HTTP ${answer.status}${answer.body.error === undefined ? "" : `: ${describeError(answer.body)}`}`;
      throw new OfficeError(`Office: sign-in failed: ${reason}`);
    }
    const expiresIn = Number(answer.body.expires_in ?? 900);
    const interval = Number(answer.body.interval ?? DEFAULT_INTERVAL_S);
    const minutes = Math.ceil(expiresIn / 60);
    const controller = new AbortController();
    const done = this.#poll(profile, deviceCode, expiresIn, interval, controller.signal).finally(
      () => {
        if (this.#pending.get(key)?.controller === controller) this.#pending.delete(key);
      },
    );
    // Waiters receive the outcome themselves; `notify` covers a starter that stopped waiting.
    done.then(
      (account) => notify?.(`Office: signed in as ${account.username}`, "info"),
      (error: unknown) => {
        if (!controller.signal.aborted) notify?.(messageOf(error), "error");
      },
    );
    const signIn: DeviceSignIn = {
      prompt: `Office: sign in to Microsoft 365 (${profile.kind} account): open ${uri} and enter the code ${userCode} (expires in ${minutes} min).`,
      done,
      controller,
    };
    this.#pending.set(key, signIn);
    return signIn;
  }

  async #poll(
    profile: Profile,
    deviceCode: string,
    expiresIn: number,
    interval: number,
    signal: AbortSignal,
  ): Promise<Account> {
    const { clientId, tenant } = profile;
    const deadline = this.#options.now() + expiresIn * 1000;
    let wait = Number.isFinite(interval) && interval > 0 ? interval : DEFAULT_INTERVAL_S;
    for (;;) {
      await this.#options.sleep(wait * 1000, signal).catch((error: unknown) => {
        if (signal.aborted)
          throw new OfficeError("Office: sign-in failed: stopped by /office logout");
        throw error;
      });
      if (this.#options.now() >= deadline) {
        throw new OfficeError("Office: sign-in failed: the code expired");
      }
      const answer = await this.#post(
        `${authority(tenant)}/token`,
        {
          client_id: clientId,
          grant_type: "urn:ietf:params:oauth:grant-type:device_code",
          device_code: deviceCode,
        },
        signal,
      ).catch(rethrowSignIn);
      if (isOk(answer.status)) {
        const account = this.#accountOf(profile, answer.body);
        this.#save(account);
        return account;
      }
      const error = str(answer.body.error);
      if (error === "authorization_pending") continue;
      if (error === "slow_down") {
        wait += SLOW_DOWN_S;
        continue;
      }
      throw new OfficeError(`Office: sign-in failed: ${error ?? `HTTP ${answer.status}`}`);
    }
  }
}

function messageOf(error: unknown): string {
  return error instanceof Error ? error.message : String(error);
}

function rethrowSignIn(error: unknown): never {
  if (error instanceof RequestFailure)
    throw new OfficeError(`Office: sign-in failed: ${error.reason}`);
  throw error;
}

/** Waits for `promise`; an aborted `signal` ends the wait only. */
function waitFor<T>(promise: Promise<T>, signal: AbortSignal | undefined): Promise<T> {
  if (signal === undefined) return promise;
  if (signal.aborted) return Promise.reject(new Cancelled());
  return new Promise<T>((resolve, reject) => {
    const onAbort = (): void => reject(new Cancelled());
    signal.addEventListener("abort", onAbort, { once: true });
    promise.then(
      (value) => {
        signal.removeEventListener("abort", onAbort);
        resolve(value);
      },
      (error: unknown) => {
        signal.removeEventListener("abort", onAbort);
        reject(error);
      },
    );
  });
}

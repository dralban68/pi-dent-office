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
import { cleanLine, removeInvisible } from "./text.ts";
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
const DEFAULT_EXPIRES_S = 900;
const SLOW_DOWN_S = 5;
const DESCRIPTION_CHARS = 300;

export type Sleep = (ms: number, signal: AbortSignal) => Promise<void>;
export type Notify = (message: string, level: "info" | "warning" | "error") => void;

export interface AuthOptions {
  readonly fetch: FetchFunction;
  readonly now: () => number;
  readonly sleep: Sleep;
  readonly piDentDir: () => string;
  readonly config: () => OfficeConfig;
}

/** How a call that needs a device sign-in shows the prompt (specs/office.md#device-sign-in). */
export interface Prompter {
  readonly hasUI: boolean;
  readonly notify: Notify;
  readonly update?: (text: string) => void;
}

/** A running device sign-in; registered before its code request returns so that calls join it. */
interface DeviceSignIn {
  readonly started: Promise<Started>;
  readonly controller: AbortController;
  /** Calls still waiting for the code request; none left when it returns means nobody sees the prompt. */
  readonly callers: { waiting: number };
}

/** A running refresh; `controller` is aborted by `/office logout`. */
interface Refresh {
  readonly promise: Promise<Account | undefined>;
  readonly controller: AbortController;
}

interface Started {
  readonly userCode: string;
  readonly uri: string;
  readonly deadline: number;
  readonly done: Promise<Account>;
}

/** A prompt shown by a call; `starter` is whether that call started the sign-in. */
interface Shown {
  readonly entry: DeviceSignIn;
  readonly starter: boolean;
  readonly started: Started;
  readonly prompt: string;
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

/** A finite number above 0, else `fallback`. */
function positive(value: unknown, fallback: number): number {
  return typeof value === "number" && Number.isFinite(value) && value > 0 ? value : fallback;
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

/** specs/office.md#sign-in-errors: the text of an answer with an `error` string, else of its status. */
function describeFailure(answer: TokenAnswer): string {
  const raw = str(answer.body.error);
  if (raw === undefined) return `HTTP ${answer.status}`;
  const error = removeInvisible(raw);
  const first = str(answer.body.error_description)?.split(/\r?\n/)[0];
  const line = first === undefined ? "" : cleanLine(first);
  if (line === "") return error;
  return `${error}: ${line.length > DESCRIPTION_CHARS ? `${line.slice(0, DESCRIPTION_CHARS)}…` : line}`;
}

const failed = (reason: string): OfficeError =>
  new OfficeError(`Office: sign-in failed: ${reason}`);
const STOPPED = "stopped by /office logout";

export class Auth {
  readonly #options: AuthOptions;
  readonly #pending = new Map<string, DeviceSignIn>();
  readonly #refreshing = new Map<string, Refresh>();
  /** Failures of sign-ins that had no caller, for the next call (specs/office.md#device-sign-in). */
  readonly #unreported = new Map<string, string>();
  #unreadableReported = false;

  constructor(options: AuthOptions) {
    this.#options = options;
  }

  get storePath(): string {
    return storePath(this.#options.piDentDir());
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

  /** Posts a form; a non-JSON body is a failure unless the status already is one. */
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
    try {
      const body = jsonOf(response);
      return { status: response.status, body: isRecord(body) ? body : {} };
    } catch (error) {
      if (!isOk(response.status)) return { status: response.status, body: {} };
      throw error;
    }
  }

  #accountOf(profile: Profile, body: Record<string, unknown>, previous?: Account): Account {
    const { clientId, tenant } = profile;
    const accessToken = str(body.access_token);
    if (accessToken === undefined) throw failed("no access token");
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
    signal: AbortSignal,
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
    ).catch((error: unknown) => {
      if (signal.aborted) throw failed(STOPPED);
      return rethrowSignIn(error);
    });
    // `/office logout` stopped the refresh: its tokens are not stored.
    if (signal.aborted) throw failed(STOPPED);
    if (isOk(answer.status) && str(answer.body.error) === undefined) {
      const refreshed = this.#accountOf(profile, answer.body, account);
      this.#save(refreshed);
      return refreshed;
    }
    if (answer.body.error === "invalid_grant") {
      this.#remove(clientId, tenant);
      return undefined;
    }
    throw failed(describeFailure(answer));
  }

  /** A valid access token of `kind` (specs/office.md#tokens), signing in through `prompter` when needed. */
  async accessToken(
    kind: AccountKind,
    signal: AbortSignal | undefined,
    prompter: Prompter,
  ): Promise<string> {
    throwIfAborted(signal);
    const profile = this.profile(kind);
    const notify = prompter.hasUI ? prompter.notify : undefined;
    const signedIn = await this.#storedOrRefreshed(profile, signal, notify);
    if (signedIn !== undefined) return signedIn.accessToken;
    if (prompter.hasUI) {
      // The turn goes on while the user signs in (specs/office.md#device-sign-in).
      const shown = await this.#showPrompt(profile, signal, prompter.notify, prompter.update);
      if (shown.starter) this.#reportLater(shown.entry, profile, prompter.notify);
      throw new OfficeError(`${shown.prompt} Then call Office again.`);
    }
    const key = keyOf(profile);
    const { entry } = this.#joinOrStart(profile, false);
    const started = await awaitStarted(entry, signal);
    const earlier = this.#unreported.get(key);
    this.#unreported.delete(key);
    const prompt = `${this.#prompt(profile, started)} Then call Office again.`;
    throw new OfficeError(earlier === undefined ? prompt : `${earlier}\n${prompt}`);
  }

  /** Joins or starts the device sign-in and shows its prompt once the code is known. */
  async #showPrompt(
    profile: Profile,
    signal: AbortSignal | undefined,
    notify: Notify,
    update?: (text: string) => void,
  ): Promise<Shown> {
    throwIfAborted(signal);
    const key = keyOf(profile);
    const { entry, starter } = this.#joinOrStart(profile, true);
    let started: Started;
    try {
      started = await awaitStarted(entry, signal);
    } catch (error) {
      if (starter && error instanceof Cancelled) this.#reportLater(entry, profile, notify);
      throw error;
    }
    const earlier = this.#unreported.get(key);
    this.#unreported.delete(key);
    if (earlier !== undefined) notify(earlier, "error");
    const prompt = this.#prompt(profile, started);
    notify(prompt, "info");
    update?.(prompt);
    return { entry, starter, started, prompt };
  }

  /** `/office login`: shows the prompt, then waits for the sign-in; a starter that stops waiting still learns the outcome. */
  async #signInAndWait(
    profile: Profile,
    signal: AbortSignal | undefined,
    notify: Notify,
  ): Promise<Account> {
    const key = keyOf(profile);
    const { entry, starter, started } = await this.#showPrompt(profile, signal, notify);
    try {
      return await waitFor(started.done, signal);
    } catch (error) {
      if (!(error instanceof Cancelled)) this.#unreported.delete(key);
      else if (starter) this.#reportLater(entry, profile, notify);
      throw error;
    }
  }

  /** The outcome for a starter that stopped waiting (specs/office.md#device-sign-in). */
  #reportLater(entry: DeviceSignIn, profile: Profile, notify: Notify): void {
    entry.started
      .then((started) => started.done)
      .then(
        (account) =>
          notify(`Office: ${profile.kind} account signed in as ${account.username}`, "info"),
        (error: unknown) => {
          if (!entry.controller.signal.aborted) notify(messageOf(error), "error");
        },
      );
  }

  async #storedOrRefreshed(
    profile: Profile,
    signal: AbortSignal | undefined,
    notify: Notify | undefined,
  ): Promise<Account | undefined> {
    throwIfAborted(signal);
    const stored = this.account(profile.kind, notify);
    if (stored === undefined) return undefined;
    if (stored.expiresAt - EXPIRY_MARGIN_MS > this.#options.now()) return stored;
    if (stored.refreshToken === "") return undefined;
    const key = keyOf(profile);
    let running = this.#refreshing.get(key);
    if (running === undefined) {
      const controller = new AbortController();
      const promise = this.#refresh(profile, stored, controller.signal).finally(() => {
        if (this.#refreshing.get(key)?.controller === controller) this.#refreshing.delete(key);
      });
      // Every waiter reports the rejection; with none left it must not go unhandled.
      promise.catch(() => {});
      running = { promise, controller };
      this.#refreshing.set(key, running);
    }
    return waitFor(running.promise, signal);
  }

  /** `/office login`: signs in to `kind`, showing the prompt through `notify`; the caller reports the outcome. */
  async login(
    kind: AccountKind,
    signal: AbortSignal | undefined,
    notify: Notify | undefined,
  ): Promise<Account> {
    throwIfAborted(signal);
    const profile = this.profile(kind);
    const signedIn = await this.#storedOrRefreshed(profile, signal, notify);
    if (signedIn !== undefined) return signedIn;
    return this.#signInAndWait(profile, signal, notify ?? (() => {}));
  }

  /** `/office logout`: stops a running device sign-in and refresh of `kind` and removes its account. */
  logout(kind: AccountKind): void {
    const profile = this.profile(kind);
    const key = keyOf(profile);
    this.#pending.get(key)?.controller.abort();
    this.#pending.delete(key);
    this.#refreshing.get(key)?.controller.abort();
    this.#refreshing.delete(key);
    this.#unreported.delete(key);
    this.#remove(profile.clientId, profile.tenant);
  }

  /** The prompt, with the minutes left of the code rounded up. */
  #prompt(profile: Profile, started: Started): string {
    const minutes = Math.ceil((started.deadline - this.#options.now()) / 60_000);
    return `Office: sign in to Microsoft 365 (${profile.kind} account): open ${started.uri} and enter the code ${started.userCode} (expires in ${minutes} min).`;
  }

  /** The running device sign-in of the profile's client ID and tenant, registered at once when none runs. */
  #joinOrStart(
    profile: Profile,
    hasUI: boolean,
  ): { readonly entry: DeviceSignIn; readonly starter: boolean } {
    const key = keyOf(profile);
    const running = this.#pending.get(key);
    if (running !== undefined) return { entry: running, starter: false };
    const controller = new AbortController();
    const callers = { waiting: 0 };
    const started = this.#start(profile, key, controller, hasUI, callers);
    const entry: DeviceSignIn = { started, controller, callers };
    this.#pending.set(key, entry);
    // A failed code request ends the entry; the waiters receive the error through `started`.
    started.then(undefined, () => this.#forget(key, controller));
    return { entry, starter: true };
  }

  #forget(key: string, controller: AbortController): void {
    if (this.#pending.get(key)?.controller === controller) this.#pending.delete(key);
  }

  async #start(
    profile: Profile,
    key: string,
    controller: AbortController,
    hasUI: boolean,
    callers: { readonly waiting: number },
  ): Promise<Started> {
    const { clientId, tenant, scopes } = profile;
    const answer = await this.#post(
      `${authority(tenant)}/devicecode`,
      { client_id: clientId, scope: scopes.join(" ") },
      controller.signal,
    ).catch((error: unknown) => {
      if (controller.signal.aborted) throw failed(STOPPED);
      return rethrowSignIn(error);
    });
    const deviceCode = str(answer.body.device_code);
    const userCode = str(answer.body.user_code);
    const uri = str(answer.body.verification_uri);
    if (!isOk(answer.status) || str(answer.body.error) !== undefined) {
      throw failed(describeFailure(answer));
    }
    if (deviceCode === undefined || userCode === undefined || uri === undefined) {
      throw failed("the code response is incomplete");
    }
    if (callers.waiting === 0) {
      // Every caller stopped before the prompt was known: nobody sees it, so stop, reporting nothing.
      controller.abort();
      this.#forget(key, controller);
      throw failed(STOPPED);
    }
    const expiresIn = positive(answer.body.expires_in, DEFAULT_EXPIRES_S);
    const interval = positive(answer.body.interval, DEFAULT_INTERVAL_S);
    const deadline = this.#options.now() + expiresIn * 1000;
    const done = this.#poll(profile, deviceCode, deadline, interval, controller.signal).finally(
      () => this.#forget(key, controller),
    );
    // Waiters get the error themselves; a starter without a UI has returned, so the next call gets it.
    done.then(undefined, (error: unknown) => {
      if (!hasUI && !controller.signal.aborted) this.#unreported.set(key, messageOf(error));
    });
    return { userCode, uri, deadline, done };
  }

  async #poll(
    profile: Profile,
    deviceCode: string,
    deadline: number,
    interval: number,
    signal: AbortSignal,
  ): Promise<Account> {
    const { clientId, tenant } = profile;
    let wait = interval;
    for (;;) {
      await this.#options.sleep(wait * 1000, signal).catch((error: unknown) => {
        if (signal.aborted) throw failed(STOPPED);
        throw error;
      });
      if (this.#options.now() >= deadline) throw failed("the code expired");
      const answer = await this.#post(
        `${authority(tenant)}/token`,
        {
          client_id: clientId,
          grant_type: "urn:ietf:params:oauth:grant-type:device_code",
          device_code: deviceCode,
        },
        signal,
      ).catch((error: unknown) => {
        if (signal.aborted) throw failed(STOPPED);
        // A timeout, network error or non-JSON body does not end the sign-in (specs/office.md#device-sign-in).
        if (error instanceof RequestFailure) return null;
        throw error;
      });
      if (answer === null) continue;
      const error = str(answer.body.error);
      if (isOk(answer.status) && error === undefined) {
        const account = this.#accountOf(profile, answer.body);
        this.#save(account);
        return account;
      }
      if (error === "authorization_pending") continue;
      if (error === "slow_down") {
        wait += SLOW_DOWN_S;
        continue;
      }
      if (answer.status >= 500 || error === "temporarily_unavailable") continue;
      throw failed(describeFailure(answer));
    }
  }
}

function throwIfAborted(signal: AbortSignal | undefined): void {
  if (signal?.aborted) throw new Cancelled();
}

/** Waits for the code request of `entry`, counted as a caller while it waits. */
async function awaitStarted(
  entry: DeviceSignIn,
  signal: AbortSignal | undefined,
): Promise<Started> {
  entry.callers.waiting += 1;
  try {
    return await waitFor(entry.started, signal);
  } finally {
    entry.callers.waiting -= 1;
  }
}

function keyOf(profile: Profile): string {
  return `${profile.clientId}|${profile.tenant}`;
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

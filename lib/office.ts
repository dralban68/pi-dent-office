/** The factory of specs/office.md#test-seam: the tool, the command, and the configuration they share. */

import { homedir } from "node:os";
import { setTimeout as delay } from "node:timers/promises";

import { Auth, type Notify, type Sleep } from "./auth.ts";
import {
  ACCOUNT_KINDS,
  isAccountKind,
  loadOfficeConfig,
  piDentDir,
  type AccountKind,
  type Environment,
  type OfficeConfig,
} from "./config.ts";
import type { FetchFunction } from "./http.ts";
import { createOfficeTool } from "./tool.ts";

export interface OfficeOptions {
  readonly fetch?: FetchFunction;
  readonly now?: () => number;
  readonly sleep?: Sleep;
  readonly homeDir?: string;
  readonly env?: Environment;
  /** The configuration; read from `pi-dent.conf` once when absent. */
  readonly config?: OfficeConfig;
  /** Fixes the nonce of the untrusted markers; random when absent. */
  readonly nonce?: () => string;
}

export const USAGE =
  "Office: usage: /office login [work|personal] | logout [work|personal] | status";

export function createOffice(options: OfficeOptions = {}) {
  const fetch = options.fetch ?? ((input, init) => globalThis.fetch(input, init));
  const now = options.now ?? Date.now;
  const homeDir = options.homeDir ?? homedir();
  let config = options.config;
  const loadConfig = (): OfficeConfig => {
    config ??= loadOfficeConfig({
      cwd: process.cwd(),
      homeDir,
      ...(options.env === undefined ? {} : { env: options.env }),
    });
    return config;
  };
  const auth = new Auth({
    fetch,
    now,
    sleep: options.sleep ?? ((ms, signal) => delay(ms, undefined, { signal })),
    piDentDir: () => piDentDir(options.env ?? process.env, homeDir),
    config: loadConfig,
  });
  const tool = createOfficeTool({
    fetch,
    now,
    auth,
    confirmWrites: () => loadConfig().confirmWrites,
    ...(options.nonce === undefined ? {} : { nonce: options.nonce }),
  });

  function statusLine(kind: AccountKind, notify: Notify | undefined): string {
    const account = auth.account(kind, notify);
    return account === undefined
      ? `Office: ${kind} account not signed in`
      : `Office: ${kind} account signed in as ${account.username} (tenant ${account.tenant}, client ${account.clientId})`;
  }

  /** specs/office.md#command. */
  async function command(args: string, notify?: Notify): Promise<void> {
    // Without a UI nothing is shown, and the unreadable-store notice stays unused.
    const say: Notify = notify ?? (() => {});
    const [verb = "", target, ...rest] = args.trim().split(/\s+/);
    if (rest.length > 0 || (target !== undefined && !isAccountKind(target))) {
      say(USAGE, "warning");
      return;
    }
    try {
      const kind = target ?? auth.defaultKind(notify);
      if (verb === "login") {
        const account = await auth.login(kind, undefined, notify);
        say(`Office: ${kind} account signed in as ${account.username}`, "info");
      } else if (verb === "logout") {
        auth.logout(kind);
        say(`Office: ${kind} account signed out`, "info");
      } else if ((verb === "status" || verb === "") && target === undefined) {
        const lines = ACCOUNT_KINDS.map((each) => statusLine(each, notify));
        say(`${lines.join("\n")}\nOffice: default account ${auth.defaultKind(notify)}`, "info");
      } else {
        say(USAGE, "warning");
      }
    } catch (error) {
      say(error instanceof Error ? error.message : String(error), "error");
    }
  }

  return { tool, command, auth, loadConfig };
}

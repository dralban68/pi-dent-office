/** The factory of specs/office.md#test-seam: the tool, the command, and the configuration they share. */

import { homedir } from "node:os";
import { setTimeout as delay } from "node:timers/promises";

import { Auth, type Notify, type Sleep } from "./auth.ts";
import { loadOfficeConfig, type Environment, type OfficeConfig } from "./config.ts";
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
}

export const USAGE = "Office: usage: /office login | logout | status";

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
    homeDir,
    config: loadConfig,
  });
  const tool = createOfficeTool({ fetch, now, auth });

  /** specs/office.md#command. */
  async function command(args: string, notify: Notify): Promise<void> {
    const argument = args.trim();
    try {
      if (argument === "login") {
        const account = await auth.login(undefined, notify);
        notify(`Office: signed in as ${account.username}`, "info");
      } else if (argument === "logout") {
        auth.logout();
        notify("Office: signed out", "info");
      } else if (argument === "status" || argument === "") {
        const account = auth.account(notify);
        notify(
          account === undefined
            ? "Office: not signed in"
            : `Office: signed in as ${account.username} (tenant ${account.tenant}, client ${account.clientId})`,
          "info",
        );
      } else {
        notify(USAGE, "warning");
      }
    } catch (error) {
      notify(error instanceof Error ? error.message : String(error), "error");
    }
  }

  return { tool, command, auth, loadConfig };
}

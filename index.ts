/**
 * pi-dent-office - see specs/office.md.
 *
 * Wiring only: the `Office` tool, the `/office` command and their building blocks live in lib/.
 */

import type { ExtensionAPI } from "@earendil-works/pi-coding-agent";

import { createOffice } from "./lib/office.ts";

export default function piDentOffice(pi: ExtensionAPI): void {
  const office = createOffice();
  let reported = false;

  pi.registerTool(office.tool);

  pi.registerCommand("office", {
    description: "Microsoft 365 sign-in: /office login|logout [work|personal], /office status",
    getArgumentCompletions: (prefix) =>
      ["login work", "login personal", "logout work", "logout personal", "status"]
        .filter((value) => value.startsWith(prefix.trimStart()))
        .map((value) => ({ value, label: value })),
    handler: (args, ctx) =>
      office.command(args, (message, level) => {
        if (ctx.hasUI) ctx.ui.notify(message, level);
      }),
  });

  pi.on("session_start", (_event, ctx) => {
    const config = office.loadConfig();
    if (reported || !ctx.hasUI) return;
    reported = true;
    for (const message of config.diagnostics) {
      ctx.ui.notify(`pi-dent-office: ${message}`, "warning");
    }
  });
}

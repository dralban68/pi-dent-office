# pi-dent-office

A pi extension whose `Office` tool reads and writes Microsoft 365 (Outlook mail, calendar, Teams,
SharePoint) through Microsoft Graph, signed in by device code; `/office` manages the sign-in.

This repository follows the dev repo standard.

## Read first

| Document                                  | Holds, and when to read it                                                      |
| ----------------------------------------- | ------------------------------------------------------------------------------- |
| `specs/AGENTS.md`                         | The spec list and this repository's spec conventions — read before any spec     |
| `docs/graph.md`                           | The Graph and sign-in API facts the spec relies on — read before an action      |
| pi-dent-agent `docs/pi-extension-repo.md` | The pinned pi release, loading and running — read before touching the toolchain |

## Commands

```sh
pnpm check        # the done-set: typecheck, lint, fmt:check, test
pnpm test
pnpm typecheck
pnpm lint
pnpm fmt          # rewrites files, Markdown included
pnpm fmt:check
pi -ne -e ./      # run pi with only this extension loaded
```

## Rules

- `index.ts` is wiring only; the tool, the command and their building blocks live in `lib/`.
- Tests never reach Microsoft: they get a fake `fetch` and a temporary home through the test seam
  of `specs/office.md`.
- Tokens never appear in a tool result, error, notification, update or log line.
- No tracked file holds an absolute home path or the user's name, except the publishing fields of
  `package.json`; write `<absolute path of …>`. `test/no-personal-paths.test.ts` enforces it.
- pi-dent-office owns the `Office` tool, the `/office` command, the `office` key of
  `pi-dent.conf` and `~/.pi/pi-dent/office/`.
- Published to npm, so package.json is not private: the one accepted dev audit finding.

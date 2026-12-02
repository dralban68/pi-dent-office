# pi-dent-office specifications

Write and review specs per the `dev:writing-specs` skill, which defines the requirement keywords and
the conformance rule. This file holds only this repository's differences from it.

## Specs

| Spec        | Subject                                                                        |
| ----------- | ------------------------------------------------------------------------------ |
| `office.md` | The `Office` tool and `/office` command: actions, sign-in, token store, config |

## Differences

- A length counted in characters counts UTF-16 code units.
- Domain terms are in `.pi/pi-dent/terms.yaml`, kept with the `Terms` tool; each is defined in
  `office.md`.
- The Graph and sign-in API facts the spec relies on, with links, are in `docs/graph.md`; the
  spec's normative references name the same documents.

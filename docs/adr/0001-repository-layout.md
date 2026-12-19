# 0001: one source of rules and one layout

Date: 2026-12-19. Status: accepted.

## Decision

- `AGENTS.md` holds the rules for people and agents. Tool files point to it.
- Skills for work on this repository live in `.agents/skills`. The `skills` folder stays for the skills we publish.
- Turbo runs build, typecheck and lint in dependency order.
- Versions that manifests share live in the pnpm catalog.
- `pnpm verify` is the one local gate.

## Why

Rules were spread over several files, and each check had to be run by hand. The layout now matches our other repositories, so a person or an agent can move between them.

## What does not change

The package folders, the npm names, the `skills` and `registry` paths and the name of `release.yml`. Users and npm depend on them.

## Cost

Only build results are cached. Typecheck always runs, because some tests read the source of packages that their manifest does not list.

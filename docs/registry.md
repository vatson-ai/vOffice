# Own eve registry

eve installs integrations from any registry that serves
[shadcn registry](https://ui.shadcn.com/docs/registry) JSON over HTTP. This
repository carries its own, so people can install the extension with eve's
normal flow on day one, before (and independent of) a listing in the official
eve registry:

```bash
eve registry add '@vatsonai=https://office.vatson.ai/r/{name}.json'
eve add @vatsonai/office
```

`eve add` installs `@vatsonai/eve-office` from npm and writes
`agent/extensions/office.ts`. The tools then appear as `office__create_workbook`,
`office__create_deck`, `office__create_document`, `office__write_csv` and
`office__read_text`.

## Files

| Path | What |
|---|---|
| `registry/registry.json` | Source catalog: one `registry:item` named `office`, its npm dependency, eve version range and file target |
| `registry/extensions/office.ts` | The mount file `eve add` writes. Must equal `examples/fixture-agent/agent/extensions/office.ts`, which CI builds and type-checks |
| `tooling/registry-build.mjs` | Checks the source and writes the static output |
| `apps/docs/public/r/registry.json` | Built catalog, for `eve registry list` and `eve registry search` (not committed) |
| `apps/docs/public/r/office.json` | Built item with the file content inlined, for `eve registry view` and `eve add` (not committed) |

```bash
pnpm registry:check   # validate only (runs in CI)
pnpm registry:build   # write public/
```

The item names the package without a version, so a new npm release needs no
registry change. Rebuild and redeploy only when the mount file, the title,
the description or the eve version range changes.

## Local end-to-end check

This is how the flow was checked before the packages were on npm. A small
read-only npm registry (`tooling/local-npm.mjs`) serves the `pnpm pack`
tarballs, so `eve add` resolves `@vatsonai/*` the same way it will from
npmjs.org. A `file:` override does not work here: `eve add` runs `pnpm add
@vatsonai/eve-office`, and pnpm asks npmjs.org for the latest version before it
applies overrides, which fails with a 404 while the package is unpublished.

```bash
# 1. Build, pack, build the registry (in this repository)
pnpm install && pnpm build
for p in office-spec office-compile office-render office-read eve-office; do
  (cd packages/$p && pnpm pack --pack-destination "$TMP/tarballs")
done
pnpm registry:build

# 2. Serve the registry and the tarballs (two terminals)
(cd public && python3 -m http.server 4873 --bind 127.0.0.1)
node tooling/local-npm.mjs "$TMP/tarballs" 4874

# 3. A fresh eve agent
cd "$TMP" && npx eve@1.3.0 init agent-app -n && cd agent-app
echo '@vatsonai:registry=http://127.0.0.1:4874/' > .npmrc   # scope only
# allow the IronCalc native build: add `"@ironcalc/nodejs": true` under allowBuilds in pnpm-workspace.yaml
eve registry add '@vatsonai=http://127.0.0.1:4873/r/{name}.json'
eve registry list --registry http://127.0.0.1:4873/r/registry.json
eve registry view @vatsonai/office
eve add @vatsonai/office --yes
eve build && eve info --json   # lists the office__* tools
```

To run a turn without a model provider, copy `examples/fixture-agent/agent/lib/script.ts`
and the fixture evals into the scratch agent, set the model to
`mockModel({ respond })` from `eve/evals`, `pnpm add @vatsonai/office-spec`,
and run `eve eval`.

Result on 2026-11-22 (eve 1.3.0, Node 26, pnpm 12): `registry add`, `list`,
`view` and `add` succeeded; `eve build` succeeded; `eve info` listed the five
tools; `tsc` passed in the scratch agent (its scaffold uses zod 4, the package
uses zod 3, no conflict); the four offline evals (workbook, deck, document,
csv) passed, 12 of 12 gates.

## Hosting

Live at `https://office.vatson.ai/r/{name}.json`, served as static files by the docs site (`apps/docs`, office.vatson.ai). The docs build runs `tooling/registry-build.mjs --out apps/docs/public` first, so every docs deploy ships the registry from `registry/` in the same commit. No copy step and no product deploy.

The official eve registry declined the item (vercel/eve#6958: Zod 3 next to eve's Zod 4, plus native and WASM binaries). With the move to Zod 4 the first reason is gone.

The options considered before:

| Option | For | Against |
|---|---|---|
| **A. A path on vatson.ai: `https://vatson.ai/r/{name}.json`** (proposed) | The URL carries the brand and does not move if this repository moves. Site logs count registry fetches (a launch metric). Independent of this repository being private or public | A copy step: `pnpm registry:build`, then put `public/r/*.json` into the static files of the vatson.ai web app and deploy it. Rare, see above |
| B. GitHub Pages from this repository (`.github/workflows/registry-pages.yml`, manual) | Fully automatic from this repository | A Pages site from a private repository needs a paid plan, and the site is public anyway. The default URL (`<organisation>.github.io/eve-office/r/{name}.json`) shows the organisation name, not the brand, unless a custom domain such as `registry.vatson.ai` points at it |

Chosen: neither. A third option, C, serves the files from the docs site at office.vatson.ai, a URL we promise to keep (`https://office.vatson.ai/r/{name}.json`). It keeps the brand and needs no product deploy. **B** stays the standby. The Pages workflow is
`workflow_dispatch` only and does nothing until Pages is enabled in the
repository settings.

Publish the registry only after the packages are on npm: until then `eve add`
fails at the install step for everyone outside this machine.

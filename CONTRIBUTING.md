# Contributing

Thank you for helping. Bug reports with a small spec that shows the problem
are the most useful thing you can send. Please follow the
[code of conduct](CODE_OF_CONDUCT.md). Report security problems privately, as
[SECURITY.md](SECURITY.md) explains.

## Ways to help

- **Report a file it gets wrong.** Open a [bug report](https://github.com/vatson-ai/vOffice/issues/new?template=bug_report.yml)
  with the spec (or the prompt) and a screenshot of the page. A file that
  looks wrong in Excel, Word or PowerPoint is a bug, even if no check failed.
- **Pick an issue.** Issues labelled
  [`good first issue`](https://github.com/vatson-ai/vOffice/labels/good%20first%20issue)
  are small and have a pointer to the code. Comment on the issue before you
  start, so two people do not do the same work.
- **Add a locale** (see [below](#add-a-locale)): number and date formats,
  paper size and a few labels.
- **Improve the docs.** If a step did not work for you, fix it.
- **Propose something bigger** (a new tool, a new file format, a new slide
  kind) in a [feature request](https://github.com/vatson-ai/vOffice/issues/new?template=feature_request.yml)
  first, so we can agree on the shape before you write code.

## Where things are

| Package | What it does |
|---|---|
| `packages/office-spec` | the spec schemas, checks, design rules and locales |
| `packages/office-compile` | spec to `.xlsx`, `.pptx`, `.docx` and `.csv` |
| `packages/office-render` | preview, layout findings, PDF export, recalculation |
| `packages/office-read` | Office files to text |
| `packages/office-style` | the style of an example file as rules |
| `packages/office-edit` | edits to existing files |
| `packages/office-tools` | the eleven tools, framework-free |
| `packages/office-mcp` | the MCP server (stdio and HTTP, MCP Apps preview) |
| `packages/ai-sdk-office` | AI SDK tools |
| `packages/eve-office` | the eve extension |
| `apps/docs` | the docs site at office.vatson.ai (not published; [deploy notes](docs/site-deploy.md)) |

A bug in a made file is almost always in `office-compile`; a wrong finding is
in `office-spec` or `office-render`; a tool that behaves differently in MCP,
the AI SDK and eve is in `office-tools`.

## Pull requests

1. Fork, branch from `main`, and keep the pull request to one change.
2. Run the [checks](#checks) and add a [changeset](#changesets).
3. Open the pull request and fill in the template.
4. CodeRabbit reviews every pull request automatically within a few minutes.
   Treat its comments as suggestions: fix what is right, and reply to what is
   not. A maintainer reviews after that, usually within two working days.
5. A maintainer squash-merges when CI is green.

## Set up

- Node 24 (see `.nvmrc`). The engine packages, `@vatsonai/office-tools` and
  `@vatsonai/office-mcp` also run on Node 22; `@vatsonai/eve-office`,
  `@vatsonai/ai-sdk-office` (its tests run ai 7) and the example agents are
  checked on 24. `@vatsonai/eve-office` needs Node 24 to build and to run, so
  the root `pnpm build` needs Node 24; on Node 22 build the engine packages
  with `pnpm -r --filter "./packages/office-*" run build`. Building needs
  Node 22.18 or newer on 22, or 24.11 or newer on 24 (tsup 9). The built
  packages other than `@vatsonai/eve-office` run on any Node 22.
- pnpm 9: `corepack enable` picks the version in `package.json`.
- Optional: LibreOffice and Poppler (`soffice`, `pdftoppm`). Without them the
  render, recalc and layout tests skip, and `pnpm samples` does not run.
  Debian or Ubuntu: `sudo apt-get install -y --no-install-recommends libreoffice-calc libreoffice-impress libreoffice-writer poppler-utils fonts-crosextra-carlito`.
  Carlito sets Calibri, the default font of the files, with the same widths;
  without it the renders use another font and the text-fit numbers drift.
  The macOS and Windows LibreOffice builds bring Carlito with them.
  macOS: `brew install --cask libreoffice && brew install poppler`.

```bash
pnpm install
pnpm build
pnpm test
```

## Checks

CI runs all of these. Run them before you open a pull request.

| Command | What it checks |
|---|---|
| `pnpm build` | ESM and `.d.ts` for every package (tsup; `eve extension build` for eve-office) |
| `pnpm typecheck` | `tsc --noEmit` in every package |
| `pnpm lint` | `publint` on every package |
| `pnpm check:code` | Biome lint on `packages/*/src`, `packages/*/__tests__`, `scripts` and `apps/docs` (rules and the reasons for the ones that are off in `biome.jsonc`; Biome does not format) |
| `pnpm test` | vitest; LibreOffice tests skip when it is not installed |
| `pnpm pack:check` | packs each package, installs the tarballs in an empty project, compiles a sample, runs the office-mcp command over stdio, mounts eve-office in a fresh agent, runs one ai-sdk-office tool |
| `pnpm readme:check` | the README code blocks equal the files in `examples/readme` |
| `pnpm --filter office-readme-examples typecheck` | those files compile |
| `pnpm name:check` | no company or product names outside the agreed places |
| `pnpm secret:check` | no key-shaped values and no env files in tracked files (`--history` checks the whole git log) |
| `pnpm licences:check` | `THIRD_PARTY_NOTICES` matches the production dependency tree |
| `pnpm workflow:check` | every workflow is read-only, drops the checkout token and pins actions to commit SHAs |

### Pipeline

| Check | What | Where it runs |
|---|---|---|
| `ci-ok` (`ci.yml`) | passes when `check`, `render`, `scorecard` and `docs` passed; the one check branch protection requires. The rows after `docs` are separate checks it does not wait for | every push to main and every pull request |
| `check (22)`, `check (24)` (`ci.yml`) | the repository checks above and `check:code`; on Node 24 build, typecheck, lint, tests and `pack:check` for every package, a typecheck of the example agents and the README examples, and the scenario tests; on Node 22 the same for the engine packages (`packages/office-*`) only | every push to main and every pull request |
| `render` (`ci.yml`) | the tests with LibreOffice and Poppler, OOXML schema checks, fuzzing and perf budgets | every push to main and every pull request |
| `scorecard` (`ci.yml`) | the office file scorecard: passes on the briefs, fails on seeded defects | every push to main and every pull request |
| `docs` (`ci.yml`) | the docs site: generated pages up to date, typecheck, `next build` | every push to main and every pull request |
| `analyze` (`codeql.yml`) | CodeQL code scanning for TypeScript, JavaScript and the workflows | public repository: push to main, pull requests, weekly |
| `dependency-review` | fails a pull request that adds a dependency with a high or critical advisory | public repository: pull requests |
| OpenSSF Scorecard (`scorecard.yml`) | supply-chain score, published for the badge and to code scanning | public repository: push to main, weekly |
| Dependabot (`.github/dependabot.yml`) | one grouped pull request a week for minor and patch updates, eve on its own, actions grouped | weekly |
| Vercel | preview deployment of the docs site | pull requests in the development repository |

A new push to a pull request cancels the CI run still going for the older
commit.

Never commit keys, tokens or `.env` files. Use environment variables in your
shell, not in files in the repository. `pnpm secret:check` fails the build if
one gets in.

## Changes that change files

A change to how a file looks or what it contains needs:

1. A test that fails without the change. Run it once without your fix and
   say so in the pull request.
2. A look at the result. Render the file (`renderToPngs` in
   `@vatsonai/office-render`, or `pnpm samples` for the README samples) and
   look at the pages.
3. Plain English in anything a model or a person reads: tool descriptions,
   schema descriptions, findings, docs. Short sentences.

## Changesets

Every change a user of a package can notice needs a changeset:

```bash
pnpm changeset
```

Pick the bump by semver. While the packages are 0.x, a spec change that breaks
stored specs is a minor bump and needs a migration note. The ten packages
share one version: every release moves all ten to it, also the ones without
changes, so packages of the same version always work together. To release:

1. A maintainer runs `pnpm version-packages` on a branch. It turns the
   changesets into version bumps and `CHANGELOG.md` entries.
2. The branch merges through a normal pull request. On that push to main,
   the release workflow publishes every package whose version is not on npm
   yet, with provenance, through npm trusted publishing (no token).
3. The maintainer runs `git pull && pnpm release:tag` on main: it tags
   `v<version>` and every package, pushes the tags and writes the GitHub
   release from the changelogs (`--dry-run` prints the notes first).

## Commits

- One logical change per commit, with a message that says what and why.
- Sign off every commit (`git commit -s`). The sign-off states that you may
  contribute the change under the project's licence (the
  [Developer Certificate of Origin](https://developercertificate.org/)).
- Signed commits (GPG or SSH) are welcome. The `main` branch may require them.

## Add a locale

Locales control number and date formats, paper size, spelling language and a
few labels. They never imply a country's law or tax rules.

1. `packages/office-spec/src/rules.ts`: add the tag to `LOCALE_CONVENTIONS`
   (language, Excel date format, default money format) and the language to
   `LANGUAGE_DEFAULT_REGION`.
2. `packages/office-compile/src/xlsx/compile.ts`: add the word for "Total" to
   `TOTAL_LABEL`.
3. `docs/design-rules.md`: add a row to the locale conventions table.
4. Add a test that compiles a workbook in the new locale and checks the
   formats, as the existing locale tests do.
5. Add a changeset.

Paper size follows the region: Letter for the US and Canada, A4 elsewhere
(`paperFor` in `packages/office-compile/src/xlsx/print.ts`).

## Regenerate pictures

- Samples: `pnpm build && pnpm samples` (needs LibreOffice and Poppler).
- Drawings: edit `docs/diagrams/src/spec.mjs` and render it with an
  Excalidraw spec engine, or edit the `.excalidraw` files at excalidraw.com and
  export the SVG.

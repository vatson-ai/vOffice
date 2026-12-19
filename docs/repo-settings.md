# Repository settings

Settings for the public repository `github.com/vatson-ai/vOffice` and the npm
packages. Nothing here is applied by code; a maintainer sets it by hand once.

## GitHub repository

- **Description:** Word, Excel, PowerPoint and CSV files for AI agents, and reading them back as text.
- **Homepage:** `https://github.com/vatson-ai/vOffice#readme` until a project page exists.
- **Topics:** `eve`, `eve-extension`, `ai-agents`, `llm`, `docx`, `xlsx`,
  `pptx`, `csv`, `office`, `excel`, `powerpoint`, `word`, `typescript`,
  `mcp`.
- **Features:** Issues on, Discussions optional, Wiki off, Projects off.
- **Security:** private vulnerability reporting on (Settings, Code security);
  Dependabot alerts and Dependabot security updates on; secret scanning and
  push protection on. Code scanning: leave CodeQL "default setup" off, since
  `codeql.yml` is the advanced setup and the two cannot run side by side.
- **Actions:** Settings, Actions, General, Workflow permissions: "Read
  repository contents and packages permissions"; "Allow GitHub Actions to
  create and approve pull requests" off.
- **Pull requests:** squash merge only, default message "pull request title
  and description"; delete head branches after merge.

## Branch protection for `main`

- Require a pull request with one approving review; dismiss stale approvals.
- Require status checks to pass. The required checks:

  | Repository | Required checks |
  |---|---|
  | the private development repository | `ci-ok` |
  | the public repository `github.com/vatson-ai/vOffice` | `ci-ok`, `dependency-review`, `analyze (javascript-typescript)`, `analyze (actions)` |

  `ci-ok` (from `ci.yml`) passes only when every CI job passed (`check (22)`,
  `check (24)`, `render`, `scorecard`, `docs`), so a new or renamed CI job
  needs no change here. The code scanning and dependency review jobs run only
  in the public repository; in the private one they are skipped, so do not
  require them there.
- Require branches to be up to date before merging.
- Require signed commits (optional, see CONTRIBUTING).
- Require linear history. No force pushes, no deletions.
- Apply the rules to administrators too.

## One-time steps for the maintainer

1. **Create the repository** github.com/vatson-ai/vOffice (organisation
   display name "vatson.ai"), public, without a README (the repository has
   one). Push `main`.
2. **Create the npm organisation** for the `@vatsonai/` scope and add the
   maintainers. The packages publish as public (`publishConfig.access`).
3. **Publishing:** set up npm trusted publishing for each of the ten
   packages (package settings on npmjs.com, "Trusted publisher": GitHub
   Actions, repository github.com/vatson-ai/vOffice, workflow `release.yml`). Trusted
   publishing needs each package to exist on npm, so for the very first
   release either publish once by hand from a clean checkout
   (`pnpm build && pnpm changeset publish`), or add an npm automation token
   as the repository secret `NPM_TOKEN`; remove the secret once trusted
   publishing works. The workflow publishes with provenance either way. See
   "Release flow" below for how versions get to main.
4. **Dependency updates:** Dependabot reads `.github/dependabot.yml`
   (weekly: one grouped pull request for minor and patch updates, eve on its
   own pull request, GitHub Actions grouped). Nothing to install; Dependabot
   version updates are on as soon as the file is on the default branch.
5. **Labels:** `bug`, `enhancement`, `dependencies` and `eve-latest` (the daily
   eve check creates the last one if it is missing).
6. **Code of conduct reports** arrive through private vulnerability
   reporting (see Security above), with a title that starts with "Code of
   conduct".
7. **First release:** on a branch, run `pnpm version-packages`. It consumes
   `.changeset/first-release.md`, sets all ten packages to 0.1.0 and writes
   the changelogs. Open a pull request, review, merge. The release workflow
   then publishes the ten packages (see "Release flow").
8. **Registry hosting:** see [registry.md](registry.md).

## Release flow

GitHub Actions never writes to this repository: no push, no tags, no pull
requests. Every workflow has read-only `contents`, every checkout drops its
token (`persist-credentials: false`), and `pnpm workflow:check` (run in CI)
fails on `contents: write`, `pull-requests: write`, `git push` or the
changesets action.

1. Contributors add changesets with `pnpm changeset`.
2. To release, a maintainer runs `pnpm version-packages` on a branch,
   commits the version and changelog changes, and merges them through a
   normal pull request.
3. On the push to main, `release.yml` builds, tests and runs `pack:check`.
   It publishes only when no unconsumed changeset is left on main and at
   least one package version is not on npm yet. `changeset publish` skips
   versions that already exist and publishes the rest with provenance.
4. The maintainer tags the release from their own machine:
   `git pull && pnpm changeset tag && git push --tags`.

A manual run (Actions, Release, "Run workflow") defaults to a dry run: it
builds and prints the unpublished versions, and publishes nothing.

The release job needs only `id-token: write` (provenance and trusted
publishing). It never publishes from a pull request.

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
7. **Releases:** see [releasing.md](releasing.md).
8. **Registry hosting:** see [registry.md](registry.md).

## Release flow

[releasing.md](releasing.md) describes it. GitHub Actions never writes to a
branch. Only `release.yml` may push a release tag and write a GitHub release.
Every checkout drops its token, and `pnpm workflow:check` (run in CI) fails
when a workflow asks for more.

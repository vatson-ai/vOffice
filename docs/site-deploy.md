# Deploy the docs site

The docs site (`apps/docs`, Next.js and Fumadocs) is served at
[office.vatson.ai](https://office.vatson.ai) from a Vercel project. These are
the steps to create that project once. Nothing here runs in CI.

## Project settings

| Setting | Value |
|---|---|
| Git repository | this repository, branch `main` |
| Framework preset | Next.js |
| Root directory | `apps/docs` |
| Include files outside the root directory | on (the default). The build reads `docs/assets`, `docs/diagrams`, `examples/files` and `packages/*/CHANGELOG.md` |
| Install command | `pnpm install --frozen-lockfile` (the default for a pnpm lockfile) |
| Build command | `pnpm build` (the default; runs `scripts/copy-assets.mjs`, then `next build`) |
| Output directory | the default (`.next`) |
| Node.js version | 24.x |
| Environment variables | none |

The build does not need the packages built: the tools reference and the spec
field tables are generated files in `content/docs`, committed with the change
that changes a schema.

## Domain

1. In the project, open Settings, Domains, and add `office.vatson.ai`.
2. If the `vatson.ai` zone is on Vercel DNS, the record is added for you.
   Otherwise add the record Vercel shows, usually a `CNAME` from `office` to
   `cname.vercel-dns.com`.
3. Wait for the certificate, then open https://office.vatson.ai.

The site sets `metadataBase`, the sitemap (`/sitemap.xml`), `robots.txt`
and the share images for this domain (`siteUrl` in `apps/docs/lib/shared.ts`).
For another domain, change `siteUrl` first.

## Optional: build only when the docs change

Settings, Git, Ignored Build Step, with this command:

```bash
[ -n "$VERCEL_GIT_PREVIOUS_SHA" ] && git diff --quiet "$VERCEL_GIT_PREVIOUS_SHA" HEAD -- ':/apps/docs' ':/docs' ':/examples/files' ':/registry' ':/tooling/registry-build.mjs' ':/packages/*/CHANGELOG.md' ':/pnpm-lock.yaml' || exit 1
```

Vercel skips the build when the command exits 0 (nothing in those paths
changed) and builds when it exits 1. Any other exit code fails the
deployment, so every other outcome is turned into `exit 1`. The field is
limited to 256 characters; this command is 231.

It compares with the last successful deployment (`VERCEL_GIT_PREVIOUS_SHA`), not
the previous commit, so a change whose build failed is still built by the next
push. When that variable is empty (the first deployment of a branch) the guard
exits 1, and when it names a commit that is not in the clone `git diff`
exits 128 and `|| exit 1` turns that into a build.

The command runs in the project's Root Directory (`apps/docs`), so every path
starts with `:/` (relative to the top of the repository). Without it the
paths point inside `apps/docs`, nothing ever matches, and every build is
skipped.

## Before you merge a change to the tools or the specs

Regenerate the reference pages from the schemas and commit the result:

```bash
pnpm build
pnpm --filter docs generate         # writes content/docs/reference/tools.mdx and the spec field tables
pnpm --filter docs generate:check   # fails when they are out of date
pnpm --filter docs build
```

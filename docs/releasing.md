# Releasing

All ten packages share one version and are released together. Releases are automatic.

## What happens

1. A pull request that changes package code brings a changeset (`pnpm changeset`). CI checks this. Use `pnpm changeset --empty` when a user cannot notice the change.
2. Once a day, `release.yml` looks for changesets on `main` that no release has used. Without one, nothing happens. A dependency update that reaches users gets a patch changeset by itself.
3. The workflow makes a release commit **beside** `main`, with the new versions and changelogs. It builds, tests and packs that commit and pushes only its tag, `vX.Y.Z`.
4. It publishes the packed files to npm, installs the new version from npm in an empty project, audits it and makes a workbook, a deck and a document.
5. It writes the GitHub release.

`main` never changes during a release, so its versions and changelogs are older than npm between syncs. To bring them up to date, run `pnpm release:sync` on a branch and open a pull request. Do this about once a week. A release does not need it.

## What needs a person

- **A minor or major release.** The daily run stops when the changesets ask for one. A maintainer starts it: Actions, Release, "Run workflow", with "publish" on and the biggest step set to `minor` or `major`.
- **A release right now.** The same button with the step left at `patch`.
- **A rehearsal.** The same button with "publish" off. It cuts, builds and tests the release and stops there.

## When a release fails

| Where | What to do |
|---|---|
| Before the tag | Nothing is public. Fix `main`. The next run tries again. |
| After the tag | The workflow opens an issue with the label `release-blocked`. While it is open, no release starts. Fix the cause, then run the workflow with "publish" on and the tag in the "tag" field. Packages that are on npm already are skipped. Then close the issue. |
| A published version is bad | npm versions cannot be replaced. Merge a fix with a changeset and start a release. Warn users of the bad version with `npm deprecate`. |

When npm refuses a release, read [the runbook](runbooks/npm-publish-refused.md).

## Safety

- The jobs that run package code have no write access. The jobs that can push a tag or publish run no package code. `pnpm workflow:check` enforces this.
- npm accepts releases only from `release.yml` in this repository (trusted publishing). The workflow uses no npm token. Do not rename the file.
- The provenance on npm names the commit on `main` that the release was made from. The tag holds the exact versions and changelogs.

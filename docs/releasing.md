# Releasing

All ten packages share one version and are released together.

1. Each change that a user can notice brings a changeset (`pnpm changeset`).
2. A maintainer runs `pnpm version-packages` on a branch and merges it through a pull request.
3. On that push to `main`, `release.yml` builds, tests and publishes every version that is not on npm yet, with provenance. It publishes nothing while a changeset is waiting.
4. The maintainer runs `git pull && pnpm release:tag`. It checks npm, pushes the tags and writes the GitHub release.

npm accepts releases only from `release.yml` in this repository (trusted publishing). Do not rename the file.

When npm refuses a release, read [the runbook](runbooks/npm-publish-refused.md).

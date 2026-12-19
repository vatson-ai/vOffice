## What and why

<!-- One or two sentences. Link the issue: Fixes #123 -->

## How it was checked

- [ ] `pnpm verify`
- [ ] `pnpm pack:check` (for a change to what the packages contain)
- [ ] A test that fails without the change (for a bug fix)
- [ ] Rendered the file and looked at it (for a change to how files look)

## Release

- [ ] A changeset (`pnpm changeset`), or this change is not visible to users of the packages
- [ ] Every commit is signed off (`git commit -s`)

<!-- No keys, tokens or .env files in the diff. No confidential files as fixtures. -->

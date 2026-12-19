# 0002: automatic releases from a tag beside main

Date: 2026-12-19. Status: accepted.

## Decision

A daily workflow releases the waiting changesets. The release commit sits beside `main` and only its tag is pushed. Patch releases start by themselves. Minor and major releases wait for a maintainer.

## Why

- Users got fixes late: version, merge, publish and tag were four steps by hand.
- `main` requires a pull request. A workflow that merged its own pull requests would need more rights than one that pushes a tag.
- One release a day is easy to follow and to undo with the next patch.

This replaces the rule that GitHub Actions never writes to this repository. It may now push a release tag and write a GitHub release, from `release.yml` only.

## Cost

- The versions and changelogs on `main` are behind npm until a sync pull request.
- The provenance on npm points to the commit on `main`, not to the release commit.
- Packages no longer get a tag each. One tag covers all ten.

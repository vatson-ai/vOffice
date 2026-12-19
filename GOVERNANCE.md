# Governance

## Roles

- **Maintainers** review and merge pull requests, cut releases and decide the roadmap. They are listed in [`.github/CODEOWNERS`](.github/CODEOWNERS).
- **Contributors** are everyone who sends an issue, a discussion, a review or a pull request.

A contributor who has landed several good pull requests and reviews others' work can be asked to become a maintainer.

## Decisions

Small changes are decided in the pull request. Larger ones (a new tool, a new file format, a breaking change to a spec) start as a feature request or a discussion; a maintainer writes down the decision there before code is merged. When maintainers disagree, the project lead decides.

## Releases

All ten packages share one version and move together. Patch releases are automatic: once a day a workflow publishes the waiting changes to npm with provenance, tags them and writes the GitHub release. A maintainer starts every minor and major release. [docs/releasing.md](docs/releasing.md) has the details. Versions follow semver; before 1.0, a minor version may change a spec field, and its changelog says how to move.

## Code of conduct

Everyone follows the [code of conduct](CODE_OF_CONDUCT.md). Maintainers enforce it.

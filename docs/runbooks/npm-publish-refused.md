# npm refuses a release

**Sign:** the release workflow fails in "Publish to npm" with `ENEEDAUTH`, `E404` on a publish, or `EOTP`.

**Cause:** npm did not accept the trusted publisher of a package. A new trusted publisher expires when it publishes nothing within 2 days ([npm docs](https://docs.npmjs.com/trusted-publishers)). Renaming the repository also breaks it.

## Check

In your own terminal, signed in to npm with two-factor authentication:

```bash
npm trust list @vatsonai/office-spec
```

There must be one entry, with this repository and the file `release.yml`. Check all ten packages.

## Fix

For each package with a wrong or expired entry:

```bash
repo=$(gh repo view --json nameWithOwner --jq .nameWithOwner)
npm trust revoke @vatsonai/office-spec --id=<id from the list>
npm trust github @vatsonai/office-spec --file release.yml --repo "$repo" --allow-publish
```

Fix all ten before you publish. The packages depend on each other, so a partial release does not install.

Then publish within 2 days: run the Release workflow with "publish" on and the failed tag in the "tag" field. npm can take a few minutes to show a new version.

## After

The workflow checks the new version by itself. To check it by hand, run `pnpm release:verify 0.3.3`. Then close the `release-blocked` issue.

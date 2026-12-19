# npm refuses a release

**Sign:** the release workflow fails in "Publish to npm" with `EOTP` or "This operation requires a one-time password".

**Cause:** npm did not accept the trusted publisher, so the workflow fell back to a token that needs a password. A new trusted publisher expires when it publishes nothing within 2 days ([npm docs](https://docs.npmjs.com/trusted-publishers)). Renaming the repository also breaks it.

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

Then run the failed workflow again within 2 days. npm can take a few minutes to show a new version.

## After

Install the new version in an empty folder, run `npm audit`, and make one file of each type.

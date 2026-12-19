# Office quality relay gates

Use Node 24, selected with `npx -y -p node@24 -c '<command>'` when the shell default is older. Install with `pnpm install --frozen-lockfile`. This is the public Office repository, not the private application monorepo.

## Each implementation iteration

Run the touched package build and typecheck, and relevant regression tests with `vitest run --maxWorkers=2` (via package exec where needed). Run `pnpm check:code`, `pnpm name:check`, `pnpm repo:check`, and `pnpm secret:check` before commits. Do not mask failures. Render changed document fixtures and inspect the actual PNGs at readable resolution; a structural pass does not prove visual quality. Keep all output editable.

## Full and final validation

Run serially: `pnpm build`, `pnpm typecheck`, `pnpm lint`, `pnpm test`, `pnpm pack:check`, `pnpm licences:check`, `pnpm registry:check`, `pnpm readme:check`. Cap workers where supported. Run `pnpm --filter office-scenarios test`, `pnpm --filter office-readme-examples typecheck`, and the scorecard with actual renders. For docs/schema changes also run docs generation check, typecheck and build. Run `pnpm audit --prod`. Run OOXML schema/semantic validation when available. Record environment failures separately from product failures.

## Evidence and bounds

No merges, protected-branch pushes, release publishing, repository renames, production changes, paid service provisioning or external messages. Push this feature branch and update its draft PR only. No private monorepo code/history copying. Public API meanings stay frozen; add optional fields or new APIs. Preserve existing comments; add none except tool directives, licences or generated files. No reducing tests or score thresholds to create a pass. Never convert editable content into screenshots to hide layout defects.

The repository contains inherited unpublished 0.3.1 fixes and docs from PRs #48/#49. Do not claim these are released. For each new behavioral change add a normal patch changeset; do not run publish or silently bump the release line. Existing local render tools can be used by the library pipeline; independent artifact skills have their own runtime requirements and must be respected.

# Quality night relay, 2026-12-20

**Mission.** Make the Word, Excel and PowerPoint files that vOffice creates and edits visibly better and safer, one proven improvement at a time, starting with Excel row heights and chart placement.

**Run.** Started 2026-12-20 on branch `feat/quality-night-1220`, forked from `main` at `48cf6e9`. Draft PR: https://github.com/vatson-ai/vOffice/pull/63. Time budget 8 hours.

**In scope.** The packages in `packages/*`, `evals`, `examples`, `skills`, the docs pages that describe a changed feature, changesets and this ledger.

**Out of scope.** `.github`, release and security rules, version bumps, publishing, tags, new runtime dependencies, new package names, minor or major changes, paid model calls, the issues marked "good first issue", and other branches or pull requests.

**Ends when.** 8 hours after launch, or after three iterations in a row with no commit.

**How to read this.** "For the founder" is your inbox, so read it first. "Health" is the current gate status. "Landed" is what is done. "Backlog" is what comes next.

## For the founder

- Nothing on this branch is merged or released. After you merge, the next daily release ships it.

## Health

2026-12-20 at `48cf6e9`, before the first change: `pnpm verify` exit 0. `pnpm scorecard` exit 0, 9/9 briefs pass, none worse than the baseline.

## Standing rules

- Findings come from running the thing, not from reading the source.
- Commit before you exit. An uncommitted change does not survive the iteration.
- `AGENTS.md` and `.agents/skills/office-quality/SKILL.md` apply. This repository is public: no private documents, secrets, names of private projects or paths from a machine in any file or commit.
- Run tests of the packages that use the changed package, `eve-office` included.
- A renderer can recalculate cells and rebuild charts. Check the saved file as well as the picture.

## Backlog

R numbers are the items in [the first quality relay](office-agent-quality-relay.md#backlog), which has the detail. Tick the item there too when it is done.

- [ ] R10, R11. Optional workbook row heights, and chart placement that uses the real row heights and column widths. Render unequal columns and custom rows with native formulas and charts inside the print bounds.
- [ ] R12, R20. A financial workbook recipe with separate inputs and formula outputs. Changing growth must update the outputs and the chart caches.
- [ ] R13. Deck chart and number proportions. Render long titles and labels, one and two numbers, and both aspect ratios.
- [ ] R14, R25. Deck action owners and dates line up. Flag a slide that is too dense to read, and prove a two-slide repair that keeps every fact.
- [ ] Issue 33. Round-trip suite, first part: for a small set of .docx, .xlsx and .pptx files an empty plan changes no bytes and a targeted edit changes only its target. Use files made in this repository. Fix what it finds in separate items.
- [ ] R39. A seeded scorecard workbook whose print cuts its chart, so the print gate is proven to fail.
- [ ] R37. Compare saved chart categories and series bindings with the requested rows and columns. Seed a one-month shift.
- [ ] R15. Native charts with several series, negative values and long categories keep their values, units and labels.
- [ ] R36. Map rendered pages to slide ids when hidden slides are skipped. Test one hidden slide in the middle and several.
- [ ] R34. Make Word page break candidates distinguishable when a document has several manual breaks.
- [ ] R33. Grade saved Word headers and footers in their own regions. Seed a wrong header on a correct file.
- [ ] R32. Make the approval bands in the EUR fixture disjoint, and check 500, 500.01, 5,000 and 5,000.01 EUR.
- [ ] R35. Seed a clipped caption whose repaired position covers another object. Report when a person must choose.
- [ ] R31. Word totals labels that span empty cells beside them.
- [ ] R38. Compare the text clipping estimate for sheets with the print.
- [ ] R21, R22. All three format playbooks load on demand from the packed eve extension.
- [ ] R40. Measure whether the marker copy can replace the second workbook render.

## Iteration log

## Landed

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
- Run package tests with `pnpm test` in each package. `turbo run test` has no task here and fails without running one.
- `sheetSizes` and `placeCharts` in `packages/office-compile/src/xlsx/geometry.ts` are the one source for sheet and chart sizes. Use them in new checks instead of counting columns.
- `setColumnWidth(col, 0)` hides a column in the Excel engine and keeps a width set before it. Charts and comments are then placed past it.
- The default locale prints on Letter paper. `printedWidthPx` in `print.ts` gives the width text may use before it shrinks the print.

## Backlog

R numbers are the items in [the first quality relay](office-agent-quality-relay.md#backlog), which has the detail. Tick the item there too when it is done.

- [x] R11, first part. Charts are placed with the real row heights and column widths, and the review reports the cells a chart covers.
- [x] R10. Optional workbook row heights, used by chart placement and the print fit.
- [x] Sheet notes no longer run under a chart.
- [x] Charts, sparklines, column widths, tables, conditional formats and validations outside the grid are spec errors.
- [x] Charts over hidden columns keep their size.
- [x] A long sheet note no longer shrinks the print.
- [x] Sheet notes no longer print alone on page 2, or push the chart below them over the page edge.
- [ ] A long text cell shrinks the print like a long note did. Seen: a 280-character text alone in A1 over a two-column table prints the sheet at about 38 %. Decide between a wrap over the page width, as `placeNotes` does, and a review finding. Keep titles and the cell's own style as they are.
- [ ] Notes still print alone on the last page of a longer sheet. Seen: a two-column table of 88 rows at A1 with three short notes prints 3 pages, the last with only the notes. A fit to one page is too small here; try a fit to one page fewer (`setPrintFitToPages(1, n)`) when only the notes spill, or a page break that takes the last rows along.
- [ ] Row heights in the Excel playbook and skills. No guide tells an agent that `rows` exists or when to use it (a taller header, room for remarks). Add one short line and check it in an example render.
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

- 8fe0882 Excel charts no longer hide filled cells on small rows or narrow columns. Seen in renders: a 12-row chart on a 10 pt sheet hid the total row 12 rows down, and one over 4-wide columns hid 8 notes, both with no finding. Now the first ends at its own rows and the total prints. The second would shrink to 52 %, so it keeps its size and W8 reports the 8 cells.
  Gates: build, typecheck, lint, `check:repo` exit 0. Tests pass in office-compile (347), office-tools, ai-sdk-office, office-mcp and eve-office. Scorecard 9/9, none worse. `validate:ooxml` not run: the file structure is unchanged.
- ee0f691 A sheet takes `rows: [{ row, height }]` in points. Test first: 8 of 9 new tests failed on the unknown key. Rendered a sales sheet with unequal columns, formulas and a chart before and after: a 26 pt height on the row with a 3-line remark became 45.75 pt and the text is whole, the heights followed the added title row, and the chart stays on the page and clear of the source line.
  Gates: build, typecheck, lint, `check:repo`, docs `generate:check` exit 0. Tests pass in office-spec (85), office-compile (356), office-render, office-tools, ai-sdk-office, office-mcp and eve-office (78, 1 skipped). Scorecard 9/9, none worse. `validate:ooxml --tests` 0 errors in 998 files.
- e715ada Sheet notes stay clear of charts. Test first: 3 of 5 new tests failed. Rendered before and after: a 101-character note beside a chart was cut off at column E and now wraps over A:D; a chart at A8, right under the table, hid both notes and they now sit below it. Notes with no chart in the way are unchanged.
  Gates: build, typecheck, lint, `check:repo` exit 0. Tests pass in office-compile (361), office-tools, ai-sdk-office, office-mcp and eve-office (78, 1 skipped). Scorecard 9/9, none worse. `validate:ooxml --tests` 0 errors in 1022 files. Docs `generate:check` not run: no schema or docs change.
- 7ed9966 Workbook parts past XFD1048576 are spec errors that name the field. Test first: 11 cases, 10 seen failing because the spec passed (the 11th, an empty table with totals, was added with the fix). A probe of every cell reference, not only charts: a chart, sparkline, column width or table out there crashed the build, and a conditional format or validation wrote `sqref="ZZZ1:ZZZ5"` to the file. Parts that end exactly on the last column or row still build.
  Gates: build, typecheck, lint, `check:repo`, docs `generate:check` exit 0. Tests pass in office-spec (97), office-compile (361), office-render (137), office-tools, ai-sdk-office, office-mcp and eve-office (78, 1 skipped). Scorecard 9/9, none worse. No pictures compared and `validate:ooxml` not run: only the spec check changed, not the writer.
- cc4d29e Excel charts keep their size over hidden columns. Test first: 4 of 5 new tests failed. Rendered before and after with F to H hidden under a chart at E1: it printed at half its width with a wrapped title, and now prints six columns wide with the title on one line. A chart or comment on a hidden column starts at the next visible one, and W8 no longer counts hidden cells. The waterfall test now compares the hidden columns with the ones the chart reads, because the file can hold them as one `<col>` range. A hidden column of default width comes back 1 px wider.
  Gates: build, typecheck, lint, `check:repo` exit 0. Tests pass in office-compile (366), office-tools, ai-sdk-office, office-mcp and eve-office (78, 1 skipped). Scorecard 9/9, none worse. `validate:ooxml --tests` 0 errors in 999 files. Docs `generate:check` not run: no schema or docs change. Not checked in Excel itself, only in LibreOffice.
- 2f54626 A sheet note wider than the printed page wraps over the page, or over a table that is wider than the page. Test first: 4 of 5 new tests failed (the 5th guards a near chart). Rendered before and after with a 280-character note: a three-column table printed at about 40 % and one with a chart at about 55 %; both now print at full size with the note on 2 or 3 lines. Under a 16-column table the note ran past the table and now ends with it.
  Gates: build, typecheck, lint, `check:repo` exit 0. Tests pass in office-compile (371), office-tools, ai-sdk-office, office-mcp and eve-office (78, 1 skipped). Scorecard 9/9, none worse. `validate:ooxml --tests` 0 errors in 1030 files. Docs `generate:check` not run: no schema or docs change. Not checked in Excel itself, only in LibreOffice.
- 837dacb The one-page print fit counts the sheet notes. Test first: 3 of 5 new tests failed (the other 2 guard sheets that must not shrink). Rendered before and after: a 43-row table printed its three notes alone on page 2, and a chart under the notes was cut by the page break; both now print whole on one page, a little smaller. A sheet that was fitted before stays fitted unless its notes would take it under 70 %.
  Gates: build, typecheck, lint, `check:repo` exit 0. Tests pass in office-compile (376), office-tools, ai-sdk-office, office-mcp and eve-office (78, 1 skipped). Scorecard 9/9, none worse. `validate:ooxml` not run: only a page setup value changes. Docs `generate:check` not run: no schema or docs change. Not checked in Excel itself, only in LibreOffice.

## Landed

- 8fe0882 Excel chart placement on real row heights and column widths (R11, first part).
- ee0f691 Excel row heights (R10), which completes R11.
- e715ada Excel sheet notes clear of charts.
- 7ed9966 Workbook parts outside the sheet grid are spec errors.
- cc4d29e Excel charts keep their size over hidden columns.
- 2f54626 Excel prints keep their size with a long sheet note.
- 837dacb Excel sheet notes stay on the page of their table.

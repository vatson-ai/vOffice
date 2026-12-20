# Quality night relay, 2026-12-20

**Mission.** Make the Word, Excel and PowerPoint files that vOffice creates and edits visibly better and safer, one proven improvement at a time, starting with Excel row heights and chart placement.

**Run.** Started 2026-12-20 on branch `feat/quality-night-1220`, forked from `main` at `48cf6e9`. Draft PR: https://github.com/vatson-ai/vOffice/pull/63. Time budget 8 hours.

**In scope.** The packages in `packages/*`, `evals`, `examples`, `skills`, the docs pages that describe a changed feature, changesets and this ledger.

**Out of scope.** `.github`, release and security rules, version bumps, publishing, tags, new runtime dependencies, new package names, minor or major changes, paid model calls, the issues marked "good first issue", and other branches or pull requests.

**Ends when.** 8 hours after launch, or after three iterations in a row with no commit.

**How to read this.** "For the founder" is your inbox, so read it first. "Health" is the current gate status. "Landed" is what is done. "Backlog" is what comes next.

## For the founder

- The work is on the mission, but narrow so far: eleven of twenty-one changes are for Excel, three for Word and seven for PowerPoint. Deck items are now first in the backlog.
- The new Excel layouts were rendered in LibreOffice only. Open one workbook with charts and notes in Excel before you merge.
- A long text alone in its row is now saved as a merged, wrapped cell (for example A1:H1). It stays editable, but the merge is new in the file.
- An edited workbook now keeps a saved result that LibreOffice cannot compute (add-ins, LAMBDA, cube and pivot functions). The edit warns about it and the file asks Excel to recalculate on open. Such an edit takes one more LibreOffice run, about 2 seconds here. Not checked in Excel itself.
- A Word table row added after a label merged over several rows now goes under the whole group; before, it took the other rows over. Checked against the Office schemas and in LibreOffice, not in Word.
- A Word edit that changes the value of a calculated field (a cross-reference, a date) now replaces the field with plain text and warns. Otherwise Word calculates the field again and silently undoes the edit. Links and tables of contents keep their field. `replace_text` skips a match that is only a page number. Say so if you want fields never removed. Not checked in Word itself.
- `validate:ooxml --tests` does not see files made by office-edit: its hook only catches files zipped by JSZip. That is how tracked changes in a wrong order stayed unnoticed. The fix is in `tooling`, outside the scope of this run. Do you want it?
- Deck charts with few bars now have slimmer bars, and long category names stay level. Checked in LibreOffice and against the Office schemas, not in PowerPoint.
- Deck charts have new colours from the third series on, and the theme accents 3 to 6 of a new deck follow them. The first two stay the accents of the spec. Look at one deck to see if you like them. Checked in LibreOffice, not in PowerPoint.
- Value labels inside stacked and waterfall deck bars now have a fill in the colour of their bar. If someone recolours a bar in PowerPoint, the label keeps the old colour until they change it too. Checked in LibreOffice, not in PowerPoint.
- The share of a thin pie or doughnut slice now stands outside the chart on a small box in the slice colour. Its place is saved in the file, so it does not follow when someone changes the numbers in PowerPoint. Checked in LibreOffice, not in PowerPoint: look at one such pie there.
- Labels of thin neighbours in a stacked deck chart are now moved apart along the bar. Their place is saved in the file, so it does not follow when someone changes the numbers in PowerPoint. A zero in a stack has no label any more, unless its whole category is zero; that "0" now stands beside the axis line. Checked in LibreOffice, not in PowerPoint.
- Horizontal bar charts on slides now read from top to bottom, first category and first series on top. LibreOffice still prints the legend of side-by-side bars in reverse ("Plan, Revenue"). I left that: the cure is to save the series in reverse order, and then a later chart edit would give each series the colour and place of another. Check in PowerPoint whether the legend reads "Revenue, Plan" there.
- `@vatsonai/office-render` now exports `formatNumber`, because the deck compiler needs the printed width of a number. It is a small addition to the public API of that package. Say so if you want it kept internal.
- Nothing on this branch is merged or released. After you merge, the next daily release ships it.

## Health

2026-12-20 at `04cc9e1`, all five run one at a time on Node 26.8.1 (the repository asks for Node 24). All green:

| Gate | Result |
|---|---|
| `pnpm verify` | exit 0. Every test passes, 1 skipped in eve-office. No test was skipped or removed on this branch. |
| `pnpm scorecard` | exit 0. 9/9 briefs pass, none worse than the baseline. |
| `pnpm validate:ooxml --tests` | exit 0. 0 errors and 5 warnings in 1023 files. The warnings are sheets named "History" from the random fuzz tests, see the standing rules. They are not from this branch. |
| `pnpm --filter docs generate:check` | exit 0. |
| `pnpm pack:check` | exit 0. 10 packages. |

Before the first change, at `48cf6e9`: `pnpm verify` and `pnpm scorecard` exit 0.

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
- The Excel engine drops a bad table or defined name without an error. `nameProblem` in `check-workbook.ts` holds the rule; a name that passes it must reach the saved file.
- The shell keeps its folder between commands. Start each command with a full path, and run long gates in the background with the output in `.loop/tmp`.
- LibreOffice cannot compute everything Excel can. Before you trust an error from a recalculation of a file made elsewhere, compare it with a recalculation of the file before the edit.
- `validate:ooxml --tests` skips edited files. Write them to a folder and run `node tooling/ooxml-check/run.ts <folder>`.
- pptxgenjs drops a label rotation of 0. `LEVEL_LABELS_DEG` in `pptx/post-pass.ts` is how the compiler asks for level labels.
- The fuzz tests use random specs, so the number of files in `validate:ooxml --tests` changes from run to run. A `bad_sheet_name` warning for "History" comes from a name in `test-fixtures/arbitraries.ts` and is expected. Look into any other warning.
- `reviewedDocument()` in `packages/office-edit/__tests__/fixtures.ts` has merged cells, typed numbers and tracked changes. Use it for Word edit tests. `fieldDocument()` has fields and a symbol; `fieldDocument(true)` has the same fields in the short form.
- The middle of a slice (`ctr`) is the safe start for a moved pie label. LibreOffice places `outEnd` and `inEnd` labels unevenly.
- `frames` in `pptx/post-pass.ts` has the size of each chart on its slide. A label offset in the file counts from the label's normal place, as a share of the chart frame.
- `update_chart` in office-edit matches series by their order in the file. Keep that order equal to the spec.
- On a turned category axis (`maxMin`) the label position "low" of the value axis means the top. Use `nextTo` with a crossing at `max`.
- LibreOffice centres the label of a zero on the axis line, but starts it half a label outside the line when every bar is under zero. Render both cases when you move such a label.
- `chartPalette` also fills the theme accents of a new deck. A change to it shows in the theme part, so test both.

## Backlog

Ordered by value, best first. R numbers are the items in [the first quality relay](office-agent-quality-relay.md#backlog), which has the detail. Tick the item there too when it is done.

- [x] R13. Deck chart and number proportions. Rendered 16 slides in both aspect ratios; bar widths and tilted names are fixed, and the other faults seen are the next three items.
- [x] Deck chart colours that can be told apart, with readable shares on pie and doughnut slices.
- [x] Value labels inside waterfall and stacked bars that suit the colour of their bar.
- [x] Shares of thin pie and doughnut slices: none missing, none over each other.
- [x] Thin neighbours in a stacked deck chart hide each other's label, and a zero prints a "0" on a small box.
- [x] Horizontal bar charts on slides read from top to bottom, with category names clear of bars under zero.
- [x] The one "0" of an all-zero category in a stack stands clear of the axis line and the category name.
- [ ] A Word field that spans paragraphs, such as a table of contents, may be cut in half when one of its first or last paragraphs is deleted without `track`. Not reproduced yet.
- [ ] A formula that hides an add-in error, such as `IFERROR(MYADDIN(A1),0)`, can still get LibreOffice's fallback value in place of the saved one. Only results that turn into an error are compared with the file before the edit. Reproduce it first.
- [ ] Excel charts may have near-twin greys: `SERIES_COLORS` in `xlsx/compile.ts` has 7A8FA6 and 9CA3AF as series 3 and 4. Seen in the code, not in a render. `chartPalette` in `pptx/layout.ts` has the rule.
- [ ] A pie with thin slices and long legend names is small in a narrow frame. Seen: 4:3, a key figure beside it and "Wholesale and distribution" in the legend give a pie about 1.8 inches wide. `outsideShares` in `pptx/round-chart.ts` keeps room for the longest name on one line, but the program wraps it. Compare with the render before `9572bfd` first.
- [ ] Excel bar charts with values under zero may print their category names over the bars, as slides did before `1753fd8`. Not reproduced yet. Check `tickLblPos` of the category axis, and look at columns too.
- [ ] Excel saves the series of a side-by-side bar chart in reverse order (`legendInSeriesOrder` in `xlsx/post-pass.ts`). Check that chart edits and `office-read` still match each series to the right name and colour. Not reproduced yet.
- [ ] R14, R25. Deck action owners and dates line up. Flag a slide that is too dense to read, and prove a two-slide repair that keeps every fact.
- [ ] R12, R20. A financial workbook recipe with separate inputs and formula outputs. Changing growth must update the outputs and the chart caches.
- [ ] R15. Native charts with several series, negative values and long categories keep their values, units and labels.
- [ ] Notes still print alone on the last page of a longer sheet. Seen: a two-column table of 88 rows at A1 with three short notes prints 3 pages, the last with only the notes. A fit to one page is too small here; try a fit to one page fewer (`setPrintFitToPages(1, n)`) when only the notes spill, or a page break that takes the last rows along.
- [ ] A row with a long wrapped remark shows its short cells at the bottom edge. Seen: "Late supply" and "Operations" sit beside the last of six remark lines. Try top alignment for the whole row when no cell sets its own. Titles of 13 pt and more still run on one line past the page.
- [ ] Issue 33, third part. Add files saved by LibreOffice to the suite, and the deck ops and row ops in the same before and after comparison. A one-off probe of 17 LibreOffice copies (first text replaced, or A1 set to italic) found nothing wrong.
- [ ] Row heights in the Excel playbook and skills. No guide tells an agent that `rows` exists or when to use it (a taller header, room for remarks). Add one short line and check it in an example render.
- [ ] R37. Compare saved chart categories and series bindings with the requested rows and columns. Seed a one-month shift.
- [ ] R39. A seeded scorecard workbook whose print cuts its chart, so the print gate is proven to fail.
- [ ] R36. Map rendered pages to slide ids when hidden slides are skipped. Test one hidden slide in the middle and several.
- [ ] R33. Grade saved Word headers and footers in their own regions. Seed a wrong header on a correct file.
- [ ] R34. Make Word page break candidates distinguishable when a document has several manual breaks.
- [ ] R35. Seed a clipped caption whose repaired position covers another object. Report when a person must choose.
- [ ] R21, R22. All three format playbooks load on demand from the packed eve extension.
- [ ] R38. Compare the text clipping estimate for sheets with the print.
- [ ] R31. Word totals labels that span empty cells beside them.
- [ ] R32. Make the approval bands in the EUR fixture disjoint, and check 500, 500.01, 5,000 and 5,000.01 EUR.
- [ ] R40. Measure whether the marker copy can replace the second workbook render.

## Iteration log

The last five. Older ones are one line each under "Landed"; their full entries are in this file at `a2d2830`.

- 3f5bc4a Value labels inside stacked and waterfall deck bars are white or dark to suit their bar. Finished from an iteration that a usage limit cut off. Test first: 19 of 20 new tests failed (the last guards side-by-side columns). Rendered 8 slides before and 9 after: "420" on dark blue and "20" on black could not be read, and now can. A label larger than its bar sits on a box in the bar's colour, so "-8" under a thin red step reads as part of it. Thin neighbours still collide, see the backlog.
  Gates: `pnpm verify`, `check:repo`, docs `generate:check` exit 0 (office-compile 430 tests, eve-office 78 and 1 skipped). Scorecard 9/9, none worse. `validate:ooxml --tests` 0 errors in 1358 files, and 0 in the rendered deck. Not checked in PowerPoint itself.
- 9572bfd Every thin pie and doughnut slice shows its share. Test first: 10 of 12 new tests failed (the others guard wide slices). Rendered 10 slides before, and 14 in 16:9 and 14 in 4:3 after: in a pie of 60, 30, 5, 2, 2 and 1 two shares were white on white, and in a doughnut three were printed over each other; now each stands outside on a box in its slice colour, in order and apart. Charts whose shares fit keep their size.
  Gates: `pnpm verify`, `check:repo`, docs `generate:check` exit 0 (office-compile 442 tests, eve-office 78 and 1 skipped). Scorecard 9/9, none worse. `validate:ooxml --tests` 0 errors, 0 warnings in 1457 files, and 0 in the rendered decks. An older colour test now reads the text colour, because the box colour comes first in the file. Not checked in PowerPoint itself.
- 862ee3c Labels of thin neighbours in stacked deck charts stand apart, and zeros have none. Test first: 8 of 8 new tests failed. Rendered 9 slides before, and 15 in 16:9 and 6 in 4:3 after: on a column of 400, 6 and 5 only the "5" could be read, and a column with two zeros had two "0" boxes. Now up to four thin values in a row read in order, in columns, bars, 100% stacks and under zero. Waterfalls look the same.
  Gates: `pnpm verify`, `check:repo`, docs `generate:check` exit 0 (office-compile 450 tests, eve-office 78 and 1 skipped). Scorecard 9/9, none worse. `validate:ooxml --tests` 0 errors, 0 warnings in 1559 files, and 0 in the rendered decks. Not checked in PowerPoint itself. Positions come from an estimate of the plot size, so gaps vary a little.
- 1753fd8 Horizontal bar charts on slides read from top to bottom. Test first: 4 of 6 new tests failed (the others guard columns and the series order). Rendered 12 slides in 16:9 before and after, and 12 in 4:3 after: "North", first in the spec, was the lowest bar and is now the top one, with Revenue above Plan; the value axis stays at the bottom. Grey names printed on dark bars under zero now stand at the left edge.
  Gates: `pnpm verify`, `check:repo`, docs `generate:check` exit 0 (office-compile 456 tests, eve-office 78 and 1 skipped). Scorecard 9/9, none worse. `validate:ooxml --tests` 0 errors in 1596 files and the known "History" warning; 0 in the rendered decks. Not checked in PowerPoint itself. The legend of side-by-side bars is still reversed in LibreOffice.
- 818f63c The "0" of an all-zero category in a stacked deck chart stands beside the axis line. Test first: 3 of 3 new tests failed. Rendered 12 slides in 16:9 before and after and 12 in 4:3: in a bar chart "0.0M" covered the end of "East", now both can be read. The first try put the "0" back on the line when all bars are under zero, because LibreOffice starts it above the line there; a longer shift cures that (seen in 16:9). The 15 slides with thin labels show no new faults. One older test now checks that a zero is hidden by its format, because the shown zero has its own label entry too.
  Gates: `pnpm verify`, `check:repo`, docs `generate:check` exit 0 (office-compile 459 tests, eve-office 78 and 1 skipped). Scorecard 9/9, none worse. `validate:ooxml --tests` 0 errors in 1643 files and the known "History" warnings; 0 in the rendered deck. Not checked in PowerPoint itself.

## Landed

- 8fe0882 Excel chart placement on real row heights and column widths (R11, first part).
- ee0f691 Excel row heights (R10), which completes R11.
- e715ada Excel sheet notes clear of charts.
- 7ed9966 Workbook parts outside the sheet grid are spec errors.
- cc4d29e Excel charts keep their size over hidden columns.
- 2f54626 Excel prints keep their size with a long sheet note.
- 837dacb Excel sheet notes stay on the page of their table.
- 5a7a7a6 Excel prints stay readable with a long text cell.
- 78b453a Table names that Excel files would lose are spec errors.
- 32128be Workbook edits keep results that LibreOffice cannot compute, with a round-trip suite (issue 33, first part).
- 57d3463 Workbook edits that only set styles or column widths leave formula results alone.
- af57690 Word edits keep merged rows and write valid tracked changes (issue 33, second part).
- d78561f Word edits keep fields, symbols and note references.
- 7a76e07 Word edits treat short fields like any other field.
- c24e8f3 Deck charts keep slim bars and level category names (R13).
- aa0be00 Deck chart colours that can be told apart, with readable shares on slices.
- 3f5bc4a Deck value labels that can be read inside stacked and waterfall bars.
- 9572bfd Deck pies and doughnuts show the share of every thin slice.
- 862ee3c Labels of thin neighbours in stacked deck charts stand apart, and zeros have none.
- 1753fd8 Deck bar charts read from top to bottom, with names clear of bars under zero.
- 818f63c The zero of an empty category in a stacked deck chart stands clear of the axis line.

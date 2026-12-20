# Quality night relay, 2026-12-20

**Mission.** Make the Word, Excel and PowerPoint files that vOffice creates and edits visibly better and safer, one proven improvement at a time, starting with Excel row heights and chart placement.

**Run.** Started 2026-12-20 on branch `feat/quality-night-1220`, forked from `main` at `48cf6e9`. Draft PR: https://github.com/vatson-ai/vOffice/pull/63. Time budget 8 hours.

**In scope.** The packages in `packages/*`, `evals`, `examples`, `skills`, the docs pages that describe a changed feature, changesets and this ledger.

**Out of scope.** `.github`, release and security rules, version bumps, publishing, tags, new runtime dependencies, new package names, minor or major changes, paid model calls, the issues marked "good first issue", and other branches or pull requests.

**Ends when.** 8 hours after launch, or after three iterations in a row with no commit.

**How to read this.** "For the founder" is your inbox, so read it first. "Health" is the current gate status. "Landed" is what is done. "Backlog" is what comes next.

## For the founder

- Every check on pull request 63 is green at `b4b264a`, CodeQL included. Nine CodeQL alerts were there before `869c578`.
- `main` has one new commit, `f16d578` (README cover and logo, #64). It merges without conflicts, but `main` asks for an up-to-date branch before a merge.
- The work is on the mission, but narrow so far: seventeen of twenty-seven changes are for Excel, three for Word and seven for PowerPoint. Edit safety in Excel and Word comes next.
- The new Excel layouts were rendered in LibreOffice only. Open one workbook with charts and notes in Excel before you merge.
- A long text alone in its row is now saved as a merged, wrapped cell (for example A1:H1). It stays editable, but the merge is new in the file.
- An edited workbook now keeps a saved result that LibreOffice cannot compute (add-ins, LAMBDA, cube and pivot functions). The edit warns about it and the file asks Excel to recalculate on open. Such an edit takes one more LibreOffice run, about 2 seconds here. Not checked in Excel itself.
- That now includes formulas that hide the failure with `IFERROR`. Formulas that read a kept result, new ones too, are computed from it. The warning names only the cells that LibreOffice cannot compute, and says that results over them can be old. Such an edit can take two more LibreOffice runs, about 4 seconds here.
- A workbook edit now refuses to write a value into a cell that an array formula or a data table in another cell fills, as Excel does for array formulas. Before, the write passed, and the next calculation replaced the value. An edit of a workbook with dynamic arrays (`FILTER`, `SORT`) also asks Excel to recalculate on open. Not checked in Excel itself.
- An edit that would cut an array formula or a data table is now refused, as I expect Excel to do: a row insert or delete through it, or a write over its first cell alone. `set_range` over all of its cells replaces it. Edits that passed before can now fail with a clear message. Not checked in Excel itself.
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

2026-12-20 at `b475a51`, all five run one at a time on Node 26.8.1 (the repository asks for Node 24). Local gates are green. After `13dcdca`, `256bd08`, `eb332a5`, `535d78b`, `d3e040d` and `7fd6c35` `pnpm verify`, `pnpm scorecard` and the docs check were run again: exit 0.

| Gate | Result |
|---|---|
| `pnpm verify` | exit 0. Every test passes, 1 skipped in eve-office. No test was skipped or removed on this branch. |
| `pnpm scorecard` | exit 0. 9/9 briefs pass, none worse than the baseline. |
| `pnpm validate:ooxml --tests` | exit 0. 0 errors and 2 warnings in 1637 files. Both warnings are the known "History" sheet names, see the standing rules. |
| `pnpm --filter docs generate:check` | exit 0. |
| `pnpm pack:check` | exit 0. 10 packages. |
| Checks on pull request 63 | All green at `bf2b68a`, CodeQL included (0 open alerts). Also green at `b4b264a`. |

Before the first change, at `48cf6e9`: `pnpm verify` and `pnpm scorecard` exit 0.

## Standing rules

- Findings come from running the thing, not from reading the source.
- Green local gates do not cover CodeQL. At the start of an iteration run `gh pr checks 63` and fix what the last push broke.
- Do not search chart XML with a lazy pattern such as `<c:ser>[\s\S]*?</c:ser>`. CodeQL rates it as a slow regular expression. Use `between`, `firstBetween` and `replaceBetween` in `pptx/xml-spans.ts`.
- Commit before you exit. An uncommitted change does not survive the iteration.
- Run `pnpm check:repo` after the last ledger edit too. Its name check reads this file and rejects the repository path outside a full link.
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
- LibreOffice saves the functions it knows in capitals and all others in lower case (`myaddin(`). `restsOnUncomputed` in office-edit `xlsx/uncomputed.ts` uses this to find results that it cannot vouch for.
- `resultCells` in office-edit `xlsx/cells.ts` lists every cell that shows a formula result. A cell that an array formula or a data table fills has no `<f>` of its own, so a search for `<f>` misses it. `xlsx/blocks.ts` holds the rules for edits that touch such a block.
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

- [x] A chart keeps old numbers when the edit changes an input on another sheet. Done in `7fd6c35`.
- [ ] A chart that reads a defined name keeps old numbers, with no warning. Reproduced: with `[0]!Vals` (Calc!B2:B3) or `(Calc!$B$2,Calc!$B$3)` as the series, `Input!B1` from 2 to 5 saves 50 and 100 in the cells and leaves 20 and 40 in the chart. Work out names that stand for a plain range and lists of ranges in `refreshChartCaches`; for a name with a formula (`OFFSET`) and for whole columns, say in a warning that the chart can be old.
- [ ] A dynamic array that now needs fewer cells saves `#N/A`. Reproduced: `FILTER(B2:B4,B2:B4>0)` over C2:C4, with B3 set to 0, saves `#N/A` in C4 and in the total, and warns about both. Excel would shrink the array to two cells and give a total. Shrink the saved range to what the formula returns. Take care not to drop a real `#N/A`, and compute again what reads the array.
- [x] Array cells that are missing from the file: a row inserted inside a dynamic array, and files that hold only the first cell. Done in `d3e040d`.
- [ ] `set_cell` with a new formula on a one-cell array formula (`{=SUM(A1:A3*B1:B3)}`) writes a plain formula. Excel may then read one row only. Not reproduced yet; keep it an array formula if the result differs.
- [ ] Two gaps stay around kept results. (a) A function that LibreOffice knows but cannot work out (`callsUnknown` is false) does not count as a source, so old formulas over it keep their saved results, as before. (b) `restsOnUncomputed` does not follow `INDIRECT` or `OFFSET`. Neither is reproduced yet, and both are rare.
- [ ] A Word field that spans paragraphs, such as a table of contents, may be cut in half when one of its first or last paragraphs is deleted without `track`. Not reproduced yet.
- [ ] Excel saves the series of a side-by-side bar chart in reverse order (`legendInSeriesOrder` in `xlsx/post-pass.ts`). Check that chart edits and `office-read` still match each series to the right name and colour. Not reproduced yet.
- [ ] Excel charts may have two faults that slides had. Render columns and bars, with values under zero, before you change anything. (a) Near-twin greys: `SERIES_COLORS` in `xlsx/compile.ts` has 7A8FA6 and 9CA3AF as series 3 and 4; `chartPalette` in `pptx/layout.ts` has the rule. (b) Category names printed over bars under zero, as before `1753fd8`: check `tickLblPos` of the category axis. Neither is reproduced yet.
- [ ] A row with a long wrapped remark shows its short cells at the bottom edge. Seen: "Late supply" and "Operations" sit beside the last of six remark lines. Try top alignment for the whole row when no cell sets its own. Titles of 13 pt and more still run on one line past the page.
- [ ] R14, R25. Deck action owners and dates line up. Flag a slide that is too dense to read, and prove a two-slide repair that keeps every fact.
- [ ] R12, R20. A financial workbook recipe with separate inputs and formula outputs. Changing growth must update the outputs and the chart caches.
- [ ] Notes still print alone on the last page of a longer sheet. Seen: a two-column table of 88 rows at A1 with three short notes prints 3 pages, the last with only the notes. A fit to one page is too small here; try a fit to one page fewer (`setPrintFitToPages(1, n)`) when only the notes spill, or a page break that takes the last rows along.
- [ ] A pie with thin slices and long legend names is small in a narrow frame. Seen: 4:3, a key figure beside it and "Wholesale and distribution" in the legend give a pie about 1.8 inches wide. `outsideShares` in `pptx/round-chart.ts` keeps room for the longest name on one line, but the program wraps it. Compare with the render before `9572bfd` first.
- [ ] R15. Native charts with several series, negative values and long categories keep their values, units and labels.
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

The last five. Older ones are one line each under "Landed". The full entries of these five are in this file at `b475a51`, except the newest five.

For each of them `pnpm verify`, `check:repo` and the docs `generate:check` exit 0, the scorecard is 9/9 with none worse, and `validate:ooxml --tests` has 0 errors. The tests that show each fault failed before its fix; a few others guard what must not change. None was checked in PowerPoint itself. CodeQL is green for all but the newest, which is not pushed yet.

- 256bd08 Formulas over a kept Excel result are computed from it. Before, with a kept 4200, a new `=B2+1` was saved as 1 and a total stayed 4700 after its other input went from 500 to 1500. Now they are 4201 and 5700, and the chart follows. Two of three new tests failed for the wrong value, the third for the missing name in the warning. Two older tests now expect 4 and 7 cells in the warning, not 5 and 11, because their readers are computed; the saved values they check are the same. One page rendered before and after. `validate:ooxml --tests` was not run; the edited file passes the schema check.
- eb332a5 Every cell that an array formula or a data table fills is refreshed by a workbook edit. Before, with B3 changed to 900, C3 stayed 400 beside a total of 2600, and the chart stayed old, with no warning; now both show 1800. All five new tests failed first. One page rendered before and after: the pictures are equal, because LibreOffice computes arrays again on open, so the proof is the saved file. It passes the schema check; `validate:ooxml --tests` was not run.
- 535d78b Workbook edits keep array formulas and data tables whole. Before, a row insert inside `{=B2:B4*2}` put a second formula and a 0 into the table and the chart, a delete or a write over its first cell left plain numbers, and an insert above a data table turned its saved 10 and 20 into 50 and 50. Now the first three are errors that say what to do, and the input cell of the data table follows. 13 of 14 new tests failed first. Five pages rendered. The two edited files pass the schema check; `validate:ooxml --tests` was not run.
- d3e040d Workbook edits fill array formula cells that the file does not contain. Before, with only C2 of `{=B2:B4*2}` in the file, C3 and C4 stayed missing beside a total of 2600 and the chart had one point; now 1800 and 200 are saved and the chart has three. A row inserted inside `SORT` had the same gap. Two of three new tests failed first; the third guards a kept add-in array. Two pages rendered before and after: equal, because LibreOffice computes arrays again on open, so the proof is the saved file. Seven edited files pass the schema check; `validate:ooxml --tests` was not run.
- 7fd6c35 A workbook edit refreshes charts whose numbers rest on an edited cell of another sheet. Before, with `Input!B1` set from 2 to 5, the cells showed 50 and 100 but the saved chart kept 20 and 40. It also stops a wipe found on the way: a chart that reads `Calc!SomeName` or `Calc!$B:$B` lost its saved numbers when that sheet was edited. Two of three new tests failed first; the third guards charts that must not change. One page rendered before and after: equal, because LibreOffice rebuilds charts on open, so the proof is the saved file. It passes the schema check; `validate:ooxml --tests` was not run.

## Landed

The five commits in the log above have landed too.

- 869c578 Deck chart labels are found without the patterns CodeQL rates as slow.
- 818f63c The "0" of an all-zero category in a stacked deck chart stands beside the axis line.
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
- 3f5bc4a Value labels inside stacked and waterfall deck bars are white or dark to suit their bar.
- 9572bfd Every thin pie and doughnut slice shows its share, outside on a box in its slice colour.
- 862ee3c Labels of thin neighbours in stacked deck charts stand apart, and zeros have none.
- 1753fd8 Horizontal bar charts on slides read from top to bottom, and names stand clear of bars under zero.
- 13dcdca Excel results that rest on an add-in stay when `IFERROR`, `ISERROR` or `COUNT` hides the failure.

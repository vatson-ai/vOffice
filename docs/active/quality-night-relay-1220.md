# Quality night relay, 2026-12-20

**Mission.** Make the Word, Excel and PowerPoint files that vOffice creates and edits visibly better and safer, one proven improvement at a time, starting with Excel row heights and chart placement.

**Run.** Started 2026-12-20 on branch `feat/quality-night-1220`, forked from `main` at `48cf6e9`. Draft PR: https://github.com/vatson-ai/vOffice/pull/63. Time budget 8 hours.

**In scope.** The packages in `packages/*`, `evals`, `examples`, `skills`, the docs pages that describe a changed feature, changesets and this ledger.

**Out of scope.** `.github`, release and security rules, version bumps, publishing, tags, new runtime dependencies, new package names, minor or major changes, paid model calls, the issues marked "good first issue", and other branches or pull requests.

**Ends when.** 8 hours after launch, or after three iterations in a row with no commit.

**How to read this.** "For the founder" is your inbox, so read it first. "Health" is the current gate status. "Landed" is what is done. "Backlog" is what comes next.

## For the founder

- **Excel charts with values under zero were wrong in LibreOffice until `20661b9`.** A loss of 40 was drawn and labelled as a gain of 40. The numbers in the files were right, and Excel was not checked. Files made earlier keep the fault until they are made again. Default colours from the third series on, and of pies, changed too: look at one workbook.
- Excel pies and doughnuts with at most 8 slices now show percent shares on small white boxes; `showValues: false` turns them off. Slices under 3% of a doughnut get no label. Checked in LibreOffice, not in Excel: look there at a pie with thin slices, and whether a hidden share leaves an empty white box on a doughnut.
- **Side-by-side horizontal bars in Excel charts changed order in `1050ccc`: the first series is now on top, as in the table and on slides.** Before, `update_chart` changed the last series when you named the first one. The price: LibreOffice now prints the legend backwards ("Plan, Revenue"), and one test that asked for the other order now expects this. I expect Excel to print "Revenue, Plan", but that was not checked: look at one such chart there. Workbooks made earlier keep the old order, and an edit of them still meets the old fault.
- New Excel files now save page breaks above charts that the print would cut. A print can get a page longer. **Check this in Excel:** its help says that "Fit to" ignores manual page breaks, and our sheets use "1 page wide, any number tall". LibreOffice follows the breaks in that mode. If Excel does not, its print stays as it was before, and the cure is a fixed print scale.
- **Drift, seen at `23bcad3`, now turned.** The six fixes before it were all about saved results in edited Excel files, and treated rarer and rarer cases. The backlog puts visible faults near the top and groups the rare cases at the end.
- Every check on pull request 63 is green at `23bcad3`, CodeQL included. Nine CodeQL alerts were there before `869c578`.
- `main` has one new commit, `f16d578` (README cover and logo, #64). It merges without conflicts, but `main` asks for an up-to-date branch before a merge.
- The work is on the mission, but narrow so far: of thirty-five changes, twenty-four are for Excel, three for Word and eight for PowerPoint (one of them only clears CodeQL alerts).
- The new Excel layouts were rendered in LibreOffice only. Open one workbook with charts and notes in Excel before you merge.
- In an Excel row with a wrapped remark, every cell now starts at the top, unless the spec sets `valign` to middle or bottom. Figures after a wrapped label stay on its last line, as in a statement. Checked in LibreOffice, not in Excel.
- A long text alone in its row is now saved as a merged, wrapped cell (for example A1:H1). It stays editable, but the merge is new in the file.
- An edited workbook now keeps a saved result that LibreOffice cannot compute (add-ins, LAMBDA, cube and pivot functions). The edit warns about it and the file asks Excel to recalculate on open. Such an edit takes one more LibreOffice run, about 2 seconds here. Not checked in Excel itself.
- That now includes formulas that hide the failure with `IFERROR`. Formulas that read a kept result, new ones too, are computed from it. The warning names only the cells that LibreOffice cannot compute, and says that results over them can be old. Such an edit can take two more LibreOffice runs, about 4 seconds here.
- A workbook edit now refuses to write a value into a cell that an array formula or a data table in another cell fills, as Excel does for array formulas. Before, the write passed, and the next calculation replaced the value. An edit of a workbook with dynamic arrays (`FILTER`, `SORT`) also asks Excel to recalculate on open. Not checked in Excel itself.
- An edit of a workbook with dynamic arrays (`FILTER`, `SORT`) now changes how many cells they fill, as Excel does. Each such edit takes one more LibreOffice run, and two when a size changes: about 4 seconds instead of 1.3 here. Not checked in Excel itself.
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

2026-12-20, 13:53, at `23bcad3`: all five local gates are green, run one at a time on Node 26.8.1 (the repository asks for Node 24; CI runs 22 and 24).

| Gate | Result |
|---|---|
| `pnpm verify` | exit 0. Every test passes, 1 skipped in eve-office. No test was skipped or removed on this branch. |
| `pnpm scorecard` | exit 0. 9/9 briefs pass, none worse than the baseline. |
| `pnpm validate:ooxml --tests` | exit 0. 0 errors and 0 warnings in 1624 files. It does not cover files made by office-edit, see the standing rules. |
| `pnpm --filter docs generate:check` | exit 0. |
| `pnpm pack:check` | exit 0. 10 packages. |
| Checks on pull request 63 | All green at `23bcad3`, CodeQL included (0 open alerts). |

At `7670ecd` the first four gates exit 0 again. `pnpm pack:check` was not run. The checks on the pull request are all green for `b511ff0`.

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
- `chartCellReader` in office-edit `xlsx/chart-cells.ts` finds the cells behind a chart reference (ranges, lists, names). Use it instead of splitting the text of `<c:f>`.
- `validate:ooxml --tests` skips edited files. Write them to a folder and run `node tooling/ooxml-check/run.ts <folder>`.
- pptxgenjs drops a label rotation of 0. `LEVEL_LABELS_DEG` in `pptx/post-pass.ts` is how the compiler asks for level labels.
- The fuzz tests use random specs, so the number of files in `validate:ooxml --tests` changes from run to run. A `bad_sheet_name` warning for "History" comes from a name in `test-fixtures/arbitraries.ts` and is expected. Look into any other warning.
- `reviewedDocument()` in `packages/office-edit/__tests__/fixtures.ts` has merged cells, typed numbers and tracked changes. Use it for Word edit tests. `fieldDocument()` has fields and a symbol; `fieldDocument(true)` has the same fields in the short form.
- The middle of a slice (`ctr`) is the safe start for a moved pie label. LibreOffice places `outEnd` and `inEnd` labels unevenly.
- `frames` in `pptx/post-pass.ts` has the size of each chart on its slide. A label offset in the file counts from the label's normal place, as a share of the chart frame.
- `update_chart` in office-edit matches series by their order in the file. Keep that order equal to the spec, in decks and workbooks. LibreOffice prints the legend of side-by-side horizontal bars backwards; do not turn the series to please it.
- On a turned category axis (`maxMin`) the label position "low" of the value axis means the top. Use `nextTo` with a crossing at `max`.
- LibreOffice centres the label of a zero on the axis line, but starts it half a label outside the line when every bar is under zero. Render both cases when you move such a label.
- A bar series needs `<c:invertIfNegative val="0"/>`. Without it LibreOffice 26.2 drops the sign of the bar and of its label. Include values under zero in each chart render.
- A label format such as `[<0.03]"";0%` hides thin shares and follows later edits. Prefer it to fixed label places in Excel charts, where people change the numbers.
- The Excel engine drops an indent when a cell has a vertical alignment and no horizontal one. `FormatCache` in `xlsx/styles.ts` now adds "left".
- `topRows` in `sheetSizes` lists the rows whose cells start at the top. `cellLines` there counts the lines of one cell.
- `chartPalette` also colours Excel charts and fills the theme accents of a new deck. A change to it shows in the theme part, so test both.
- `chartPageBreaks` in `xlsx/geometry.ts` follows the pages of the print, and `pagePx` from `planPrintLayout` is the sheet height one page holds. Use both for other page break work, such as notes alone on the last page.
- In a sheet, `<brk id="10">` is a break above row 11. A break belongs to the row under it.
- `fitDynamicArrays` in office-edit `xlsx/spill.ts` asks LibreOffice for `ROWS` and `COLUMNS` of each dynamic array in a copy of the file. LibreOffice itself never changes the range of an array.

## Backlog

Ordered by value, best first. R numbers are the items in [the first quality relay](office-agent-quality-relay.md#backlog), which has the detail. Tick the item there too when it is done.

- [x] Look of Excel charts: values under zero, names over bars and near-twin greys (`20661b9`).
- [x] Percent shares on Excel pies and doughnuts (`91296dd`).
- [x] Side-by-side bars in Excel charts start with the first series, and chart edits find the right one (`1050ccc`).
- [x] Short cells beside a wrapped remark start at the top (`372926a`).
- [x] Charts in a long Excel sheet start on a new page when a page edge would cut them (`7670ecd`).
- [x] A dynamic array in an edited workbook takes the size of its new result, smaller or larger (`07342e3`).
- [ ] Notes still print alone on the last page of a longer sheet. Seen: a two-column table of 88 rows at A1 with three short notes prints 3 pages, the last with only the notes. A fit to one page is too small here; try a fit to one page fewer (`setPrintFitToPages(1, n)`) when only the notes spill, or a page break that takes the last rows along.
- [ ] A pie with thin slices and long legend names is small in a narrow frame. Seen: 4:3, a key figure beside it and "Wholesale and distribution" in the legend give a pie about 1.8 inches wide. `outsideShares` in `pptx/round-chart.ts` keeps room for the longest name on one line, but the program wraps it. Compare with the render before `9572bfd` first.
- [ ] A remark right of a formula without a number format touches the figure. Seen: `C4` is `=C2+C3`, `D4` is a remark, and the print reads "12800Plan figures". Right of a typed number the remark gets an indent; `isFigureCell` in `xlsx/compile.ts` does not count such a formula as a figure. Use the computed value if it is known at that point; a formula can also return text.
- [ ] Excel titles of 13 pt and more still run on one line past the page (`TITLE_PT` in `xlsx/geometry.ts`). Render one first and see how small the print gets.
- [ ] R14, R25. Deck action owners and dates line up. Flag a slide that is too dense to read, and prove a two-slide repair that keeps every fact.
- [ ] A Word field that spans paragraphs, such as a table of contents, may be cut in half when one of its first or last paragraphs is deleted without `track`. Not reproduced yet.
- [ ] R12, R20. A financial workbook recipe with separate inputs and formula outputs. Changing growth must update the outputs and the chart caches.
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
- [ ] The committed files and previews in `examples/files` were last made in #56, before this branch, so they show the old look. `pnpm examples` and `pnpm examples --respec` make them again without a model call. Look at each picture before the commit; the run also changes many binary files, so do it last.
- [ ] Rare cases in edited Excel files, none reproduced yet. (a) `set_cell` with a new formula on a one-cell array formula (`{=SUM(A1:A3*B1:B3)}`) writes a plain formula, and Excel may then read one row only; keep it an array formula if the result differs. (b) A function that LibreOffice knows but cannot work out (`callsUnknown` is false) does not count as a source, so old formulas over it keep their saved results. (c) `restsOnUncomputed` does not follow `INDIRECT` or `OFFSET`. (d) A dynamic array that reads the cells of another one is sized once, before the other changes, so its size can be one edit behind. (e) A dynamic array that cannot grow because a cell is in use keeps its first rows without a warning; Excel shows `#SPILL!`. (f) `rename_sheet` may leave `Calc!SomeName` with the old sheet name in charts and formulas: `rewriteFormula` only finds cell ranges.

## Iteration log

The last five. Older ones are one line each under "Landed".

For each of them `pnpm verify`, `pnpm scorecard` and the docs check exit 0. The tests that show each fault failed before its fix; a few others guard what must not change. None was checked in Excel itself. The notes on `validate:ooxml --tests` are from the time of each change; it passed for the whole branch at `23bcad3`, but it does not see edited files.

- 91296dd Excel pies and doughnuts show percent shares, by default with at most 8 slices. Before, they had no labels and `showValues: true` did nothing. The text is dark on a white box, so it reads on every slice. LibreOffice moves thin shares of a pie outside, clear of each other. A doughnut hides shares under 3%, through the number format. All five new tests failed first; one was then rewritten, because the engine leaves out the default `bestFit`. Sixteen charts rendered and looked at. All gates exit 0, `validate:ooxml --tests` too (1659 files, 0 errors). A pie from a template was not rendered.
- 1050ccc Side-by-side bars in Excel charts start with the first series. Before, "Plan" stood above "Revenue", and `update_chart` with the series Revenue and Forecast gave Revenue the colour of Plan, because the file had the series in reverse. All three tests failed first; one is an old render test whose expected legend order in LibreOffice is now "Actual, Budget". Four charts rendered before and after: bars follow the table, stacked bars are unchanged, the LibreOffice legend runs backwards. All gates exit 0, `validate:ooxml --tests` too (1641 files, 0 errors).
- 372926a Short cells start at the top beside a wrapped remark in Excel. Before, "Late supply" and "Operations" stood beside the last of six remark lines. It also covers remarks that the spec wraps, and table cells beside one. An indent lost by top alignment ("90second source") is back. Five of six new tests failed first; the sixth guards headers and statement rows. Four sheets rendered before and after. All gates exit 0, `validate:ooxml --tests` too (1676 files, 0 errors).
- 7670ecd A page edge no longer cuts an Excel chart in the print. Before, eight pies under a table printed with the second row cut in half, and two of three other sheets had a cut chart. The break goes above the chart, its heading and the charts beside it. An edit that adds or deletes rows keeps the break over its row; before, deleting the empty row above lost it. Six of seven new compile tests failed without the fix, and so did the edit test; the seventh guards sheets that need no break. Four sheets rendered before and after on A4, and after on Letter. All gates exit 0, `validate:ooxml --tests` too (1688 files, 0 errors), and an edited copy passes the schema check.

- 07342e3 A dynamic array in an edited workbook takes the size of its new result. Before, a `FILTER` with two rows left saved `#N/A` in the spare cell and the total. With one row left it repeated the value in every cell: a total of 900 instead of 300, without a warning. It also grows again, but never over a cell in use. Three of the first four tests failed first, one of them through a fault in its fixture, now corrected. The two tests for growth came with the code; a separate run had shown that fault. One of three edited sheets rendered before and after. `pnpm verify`, `pnpm scorecard` and the docs check exit 0. The three edited files pass the schema check; `validate:ooxml --tests` was not run, because it does not see edited files.

## Landed

The five commits in the log above have landed too.

- 20661b9 Excel charts keep the sign of bars under zero, with names clear of the bars and the deck colours.
- 220bcde Charts that read a defined name or a list of ranges are refreshed by a workbook edit.
- 7fd6c35 Charts over results on another sheet are refreshed by a workbook edit, and keep numbers that were lost before.
- 535d78b Workbook edits keep array formulas and data tables whole.
- eb332a5 Every cell that an array formula or a data table fills is refreshed by a workbook edit.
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
- 256bd08 Excel formulas over a kept result are computed from it.
- d3e040d Workbook edits fill array formula cells that the file does not contain.

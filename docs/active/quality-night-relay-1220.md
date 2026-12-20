# Quality night relay, 2026-12-20

**Mission.** Make the Word, Excel and PowerPoint files that vOffice creates and edits visibly better and safer, one proven improvement at a time, starting with Excel row heights and chart placement.

**Run.** Started 2026-12-20 on branch `feat/quality-night-1220`, forked from `main` at `48cf6e9`. Draft PR: https://github.com/vatson-ai/vOffice/pull/63. Time budget 8 hours.

**In scope.** The packages in `packages/*`, `evals`, `examples`, `skills`, the docs pages that describe a changed feature, changesets and this ledger.

**Out of scope.** `.github`, release and security rules, version bumps, publishing, tags, new runtime dependencies, new package names, minor or major changes, paid model calls, the issues marked "good first issue", and other branches or pull requests.

**Ends when.** 8 hours after launch, or after three iterations in a row with no commit.

**How to read this.** "For the founder" is your inbox, so read it first. "Health" is the current gate status. "Landed" is what is done. "Backlog" is what comes next.

## For the founder

- The work is on the mission, but narrow so far: eleven of fourteen changes are for Excel. The last three are for Word. PowerPoint has no change yet.
- The new Excel layouts were rendered in LibreOffice only. Open one workbook with charts and notes in Excel before you merge.
- A long text alone in its row is now saved as a merged, wrapped cell (for example A1:H1). It stays editable, but the merge is new in the file.
- An edited workbook now keeps a saved result that LibreOffice cannot compute (add-ins, LAMBDA, cube and pivot functions). The edit warns about it and the file asks Excel to recalculate on open. Such an edit takes one more LibreOffice run, about 2 seconds here. Not checked in Excel itself.
- A Word table row added after a label merged over several rows now goes under the whole group; before, it took the other rows over. Checked against the Office schemas and in LibreOffice, not in Word.
- A Word edit that changes the value of a calculated field (a cross-reference, a date) now replaces the field with plain text and warns. Otherwise Word calculates the field again and silently undoes the edit. Links and tables of contents keep their field. `replace_text` skips a match that is only a page number. Say so if you want fields never removed. Not checked in Word itself.
- `validate:ooxml --tests` does not see files made by office-edit: its hook only catches files zipped by JSZip. That is how tracked changes in a wrong order stayed unnoticed. The fix is in `tooling`, outside the scope of this run. Do you want it?
- Nothing on this branch is merged or released. After you merge, the next daily release ships it.

## Health

2026-12-20 at `7a76e07` (`pack:check` at `1a97e36`), run one at a time on Node 26.8.1 (the repository asks for Node 24). All green:

| Gate | Result |
|---|---|
| `pnpm verify` | exit 0. Every test passes, 1 skipped in eve-office. No test was skipped or removed on this branch. |
| `pnpm scorecard` | exit 0. 9/9 briefs pass, none worse than the baseline. |
| `pnpm validate:ooxml --tests` | exit 0. 0 errors and 0 warnings in 1043 files. |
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
- `reviewedDocument()` in `packages/office-edit/__tests__/fixtures.ts` has merged cells, typed numbers and tracked changes. Use it for Word edit tests. `fieldDocument()` has fields and a symbol; `fieldDocument(true)` has the same fields in the short form.

## Backlog

Ordered by value, best first. R numbers are the items in [the first quality relay](office-agent-quality-relay.md#backlog), which has the detail. Tick the item there too when it is done.

- [x] A long text cell shrinks the print like a long note did. Done in 5a7a7a6.
- [x] A table whose name looks like a cell reference vanishes without a word. Done in 78b453a.
- [x] Issue 33, first part. Round-trip suite over the nine example files and three hand-written files, in `packages/office-edit/__tests__/roundtrip.test.ts`. Done in 32128be.
- [x] An edit that changes no value still recalculates the workbook. Done in 57d3463.
- [x] Issue 33, second part. Merged cells, typed numbers and existing tracked changes in Word, with every Word op. Done in af57690.
- [x] Word edits lose fields. Done in d78561f.
- [x] Text across a field is not found. Done in d78561f.
- [x] Word fields in the short form (`w:fldSimple`) follow the same rules as other fields. Done in 7a76e07.
- [ ] A Word field that spans paragraphs, such as a table of contents, may be cut in half when one of its first or last paragraphs is deleted without `track`. Not reproduced yet.
- [ ] Issue 33, third part. Add files saved by LibreOffice to the suite, and the deck ops and row ops in the same before and after comparison. A one-off probe of 17 LibreOffice copies (first text replaced, or A1 set to italic) found nothing wrong.
- [ ] A formula that hides an add-in error, such as `IFERROR(MYADDIN(A1),0)`, can still get LibreOffice's fallback value in place of the saved one. Only results that turn into an error are compared with the file before the edit. Reproduce it first.
- [ ] R13. Deck chart and number proportions. Render long titles and labels, one and two numbers, and both aspect ratios.
- [ ] R12, R20. A financial workbook recipe with separate inputs and formula outputs. Changing growth must update the outputs and the chart caches.
- [ ] R14, R25. Deck action owners and dates line up. Flag a slide that is too dense to read, and prove a two-slide repair that keeps every fact.
- [ ] Row heights in the Excel playbook and skills. No guide tells an agent that `rows` exists or when to use it (a taller header, room for remarks). Add one short line and check it in an example render.
- [ ] R37. Compare saved chart categories and series bindings with the requested rows and columns. Seed a one-month shift.
- [ ] R15. Native charts with several series, negative values and long categories keep their values, units and labels.
- [ ] R39. A seeded scorecard workbook whose print cuts its chart, so the print gate is proven to fail.
- [ ] R36. Map rendered pages to slide ids when hidden slides are skipped. Test one hidden slide in the middle and several.
- [ ] R33. Grade saved Word headers and footers in their own regions. Seed a wrong header on a correct file.
- [ ] R34. Make Word page break candidates distinguishable when a document has several manual breaks.
- [ ] R35. Seed a clipped caption whose repaired position covers another object. Report when a person must choose.
- [ ] R21, R22. All three format playbooks load on demand from the packed eve extension.
- [ ] Notes still print alone on the last page of a longer sheet. Seen: a two-column table of 88 rows at A1 with three short notes prints 3 pages, the last with only the notes. A fit to one page is too small here; try a fit to one page fewer (`setPrintFitToPages(1, n)`) when only the notes spill, or a page break that takes the last rows along.
- [ ] A row with a long wrapped remark shows its short cells at the bottom edge. Seen: "Late supply" and "Operations" sit beside the last of six remark lines. Try top alignment for the whole row when no cell sets its own. Titles of 13 pt and more still run on one line past the page.
- [ ] R38. Compare the text clipping estimate for sheets with the print.
- [ ] R31. Word totals labels that span empty cells beside them.
- [ ] R32. Make the approval bands in the EUR fixture disjoint, and check 500, 500.01, 5,000 and 5,000.01 EUR.
- [ ] R40. Measure whether the marker copy can replace the second workbook render.

## Iteration log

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
- 5a7a7a6 A text cell longer than the page wraps. Test first: 6 of 7 new tests failed (the 7th guards titles, aligned and fitting texts). Rendered before and after on four sheets: a 280-character text over a two-column table printed the sheet at about 40 %, a remark list and a sheet of paragraphs even smaller; all now print at full size, and a chart no longer hides the text. Alone in its row the text is merged over empty cells; beside other cells it wraps in its own column. Up to 10 % over the page stays on one line.
  Gates: build, typecheck, lint, `check:repo` exit 0. Tests pass in office-compile (383), office-tools, ai-sdk-office, office-mcp and eve-office (78, 1 skipped). Scorecard 9/9, none worse. `validate:ooxml --tests` 0 errors in 1047 files. Docs `generate:check` not run: no schema or docs change. Not checked in Excel itself, only in LibreOffice.
- 78b453a Table names that the file would lose are spec errors. Test first: 12 of 13 new spec tests failed (the 13th guards names that work). Probed 40 names on the engine: besides "Q1" and "FY2026" it drops "R2_sales", "C2_costs", "TRUE" and "RC", and it drops defined names by the same rule. A table name used twice, or also used as a defined name, crashed the build. Rendered: "Q1" printed a blank header row; with the suggested "Table_Q1" the header is there. A compile test checks that each accepted name in a list of 23 is in the saved file.
  Gates: build, typecheck, lint, `check:repo`, docs `generate:check` exit 0. Tests pass in all ten packages (office-spec 110, office-compile 385, eve-office 78 and 1 skipped). Scorecard 9/9, none worse. `validate:ooxml` not run: only the spec check changed, not the writer.
- 32128be Edits keep Excel results that LibreOffice cannot compute. Found by the new round-trip probe: a changed label on one sheet turned eight saved results on another into `#NAME?`, `#VALUE!` or `#REF!`. Test first: 4 of 5 recalculation tests failed; the 25 round-trip tests passed. Rendered before and after: a chart over an add-in column was empty and its cells read `#NAME?`; now the numbers and bars stay. Errors that the edit causes are still written and reported.
  Gates: `pnpm verify`, docs `generate:check` exit 0 (office-edit 98 tests, eve-office 78 and 1 skipped). Scorecard 9/9, none worse. `validate:ooxml --tests` 0 errors in 1033 files. Not checked in Excel itself, only in LibreOffice.
- 57d3463 Edits that only set styles or column widths leave formula results alone. Test first: 3 tests failed for the right reason, 2 more failed on a fixture without a styles part and were rewritten before the fix. Compared the saved files: a wider column and one bold cell rewrote `TODAY()` on another sheet and dropped `calcChain.xml`; now only the sheet and the styles change, also with `recalc: "never"`. The renders are the same, because LibreOffice works out `TODAY()` itself. Formulas without a saved result are still computed, and so is a number format in a workbook that computes with the numbers as shown.
  Gates: `pnpm verify`, docs `generate:check` exit 0 (office-edit 104 tests, eve-office 78 and 1 skipped). Scorecard 9/9, none worse. `validate:ooxml --tests` 0 errors in 1030 files. Not checked in Excel itself.
- af57690 Word edits keep merged rows and tracked changes right. Found by running every Word op on a hand-made reviewed contract: 23 schema errors, now 0. Test first: 6 new tests failed. Rendered before and after: a row "South" added after "North", merged over three months, took over February and March; now it sits under all three. A copied row kept another author's insertion mark, and "Smith & Co" lost its "&" in deletions.
  Gates: `pnpm verify`, docs `generate:check` exit 0 (office-edit 112 tests, eve-office 78 and 1 skipped). Scorecard 9/9, none worse. `validate:ooxml --tests` 0 errors in 1033 files; 27 edited files checked apart, 0 errors. Not checked in Word itself.
- d78561f Word edits keep fields, symbols and note references. Test first: 14 of 15 new tests failed (the 15th guards link text). Rendered before and after: changing "30" to "14" also struck the cross-reference "2" (tracked) or turned it into plain text, and a rewrite dropped a check mark and made the new word bold; now only the words that change are marked. Text across a field is found, a comment goes around the whole field, and a tracked delete takes the codes along.
  Gates: `pnpm verify`, `check:repo`, docs `generate:check` exit 0 (office-edit 129 tests, eve-office 78 and 1 skipped). Scorecard 9/9, none worse. `validate:ooxml --tests` 0 errors in 1019 files; 27 edited files checked apart, 0 errors. Note references were tested with a symbol, not a real footnote. Not checked in Word itself.
- 7a76e07 Word fields in the short form (`w:fldSimple`) follow the field rules. Test first: the field tests now run on both forms, and 8 failed on the short one. Rendered before and after in LibreOffice: changing the cross-reference "2" to "3" left a "2" on the page, because the field was calculated again, and now shows "3". A page number was changed along with other text, and a tracked delete left an empty field. A field that the edit does not change keeps its bytes; a tracked deletion writes it in the long form, so that its codes can be marked as deleted.
  Gates: `pnpm verify`, `check:repo`, docs `generate:check` exit 0 (office-edit 148 tests, eve-office 78 and 1 skipped). Scorecard 9/9, none worse. `validate:ooxml --tests` 0 errors in 1043 files; 21 files checked apart (20 edited and their source), 0 errors. Not checked in Word itself.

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

# Workbook print coverage

A level 2 Excel preview now reports where each visible sheet lands in the default LibreOffice print. It renders a throwaway copy of the workbook with a unique marker in every printable cell, reads the markers back from the PDF and maps each page to a sheet and a cell range. The saved workbook is not changed.

| Workbook | Print coverage | Print findings | Print images |
|---|---|---|---|
| [Independent reference](../independent/cash-plan.xlsx) | "Cash flow": page 1 A1:F28, page 2 G2:H28 | `print-columns-split`, `chart-split` on "Closing cash by month" | [Page 1](independent-print-1.png), [page 2](independent-print-2.png) |
| [Public 0.3.0](../public-0.3.0/cash-plan.xlsx) | "Cash flow": page 1 A1:H28 | none | [Page 1](public-0.3.0-print-1.png) |

The independent reference prints January to May on page 1 and June with the H1 total on page 2. The line chart is cut after the May label on page 1, and its June point continues on page 2. Both warnings name the sheet and the fix (`print: { fitWidth: true }`, with landscape for a wide sheet). Page 2 starts at row 2 because the title in row 1 is merged from column A, so its covered cells carry no marker. The public 0.3.0 workbook is set to fit to width and prints all eight columns and the chart on one page. All three images were inspected at 1,400 px.

The outline line for each sheet ends with the printed pages, for example `prints on page 1 (A1:F28), page 2 (G2:H28)`, and `printCoverage` carries the same data in the preview result and the `preview_file` tool output. The print measurement took about 1.4 s per workbook here, beside a 1.5 s render.

The scorecard now counts both findings for its workbook briefs. The regular run passed 9/9 with 0 column and 0 chart splits for en-cash-plan, en-budget and pl-receivables. The seeded run failed with its five intended failures.

Unit tests cover a hidden middle sheet, a print area, a long multi-page sheet, a wide sheet, a repeated label column and a synthetic chart split. When the marker copy prints a different number of pages than the workbook, the preview skips the measurement and says so in `levelNote`.

Rendered with desktop LibreOffice 26.2.4.2 and Poppler 26.06.0 on Node 24.22.2. Reproduce with `node scripts/office-quality-relay/check-workbook-print-coverage.mjs <output-directory>` after building office-render and office-tools, with `OFFICE_SOFFICE` and `OFFICE_SOFFICE_PATH` set.

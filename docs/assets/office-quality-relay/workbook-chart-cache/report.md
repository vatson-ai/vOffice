# Saved Excel chart values

The [public 0.3.0 cash plan](../public-0.3.0/cash-plan.xlsx) has a native chart linked to `'Cash flow'!$B$12:$G$12`. The [seeded workbook](seeded.xlsx) drops the saved May point and stores 24,000 for June. Its linked cells still hold 109,622.2393344 and 127,847.128907776. Only `xl/charts/chart1.xml` differs between the two archives. The chart binding, worksheet values, formulas and styles match byte for byte.

| View | Public baseline | Seeded copy |
|---|---|---|
| Sheet image drawn from saved workbook data | [Six rising columns](baseline-sheet-1.png) | [May absent and June too short](seeded-sheet-1.png) |
| Default LibreOffice print image | [Six rising columns](print-1.png) | [Identical image](print-1.png) |

Both preview levels reported one stale and one missing chart point on the seed. LibreOffice refreshed the plot from its linked cells and returned the same 1,400 px PNG for both files. The formula row matches across the sheet images. The approximate sheet view trims the baseline text in A6, while the print view displays the full input label.

The [independent reference](../independent/cash-plan.xlsx) has a native chart linked to its own closing cash row, `'Cash flow'!$B$15:$G$15`. Its worksheet uses explicit SpreadsheetML prefixes. The preview read all 34 formulas and found no chart cache discrepancy after gaining support for those prefixes. The six-file comparison downloads retain their original bytes.

The scorecard reports numeric cache discrepancies and broken links separately. Its three workbook briefs passed, and all four 150 DPI print pages were inspected. Tests also cover sparse indexes, a hidden source sheet, quoted sheet names, uncached formulas, and broken bindings that retain a numeric cache. OOXML schema and semantic validation passed for the baseline, independent reference and seed across 42 XML parts. Chart category caches and the choice of source range require their own checks.

Reproduce the paired views with `node scripts/office-quality-relay/check-workbook-chart-cache.mjs <output-directory>` after building office-render and office-tools. Use the managed LibreOffice renderer and Poppler with `OFFICE_SOFFICE` and `OFFICE_SOFFICE_PATH` set.

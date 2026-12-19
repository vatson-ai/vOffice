# Budget vs actual, Q3 2026

Excel workbook: [budget-vs-actual.xlsx](budget-vs-actual.xlsx)

Made from a hand-written spec ([tooling/example-specs.mjs](../../../tooling/example-specs.mjs)) with `office__create_workbook`. [spec.json](spec.json) is the tool input. CI re-runs it and checks the committed file still matches.

## Brief

> Finance wants the Q3 2026 operating costs against budget for seven cost lines, with the variance in dollars and percent, and a flag on every line where the variance is more than 5%. The threshold must be easy to change.

## What to look at

- The flag threshold in B3 is an input; the Flag column is a formula that reads it.
- Conditional formatting marks flagged lines red and overspends in red text.
- A bar chart compares budget and actual per cost line.

## Tool result

1 sheet (Q3 2026), 1 chart. 26 formulas, recalculated with LibreOffice; no formula errors.

## Preview

Rendered with LibreOffice at 150 dpi, cropped to the content, every page. Excel, PowerPoint and Word may lay text out slightly differently.

![Budget vs actual, Q3 2026, preview 1](preview-1.png)

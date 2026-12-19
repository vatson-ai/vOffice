# Cash flow plan, H1 2027

Excel workbook: [cash-flow-plan.xlsx](cash-flow-plan.xlsx)

Made from a hand-written spec ([tooling/example-specs.mjs](../../../tooling/example-specs.mjs)) with `office__create_workbook`. [spec.json](spec.json) is the tool input. CI re-runs it and checks the committed file still matches.

## Brief

> A small bike shop needs a six-month cash plan from January to June 2027. Opening cash is $40,000. Sales start at $52,000 and grow 4% a month; materials are 38% of sales; rent and salaries are $21,000 a month. Show closing cash for each month and a chart of it.

## What to look at

- Blue input cells (opening cash, growth, cost share, fixed costs): change one and every month updates.
- Each month's sales, costs and closing cash are live formulas, not typed numbers.
- The totals column and the native column chart of closing cash.

## Tool result

1 sheet (Cash flow), 1 chart. 33 formulas, recalculated with LibreOffice; no formula errors.

## Preview

Rendered with LibreOffice at 150 dpi, cropped to the content, every page. Excel, PowerPoint and Word may lay text out slightly differently.

![Cash flow plan, H1 2027, preview 1](preview-1.png)

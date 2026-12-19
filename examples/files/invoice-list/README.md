# Open invoices

CSV file: [invoice-list.csv](invoice-list.csv)

Made from a hand-written spec ([tooling/example-specs.mjs](../../../tooling/example-specs.mjs)) with `office__write_csv`. [spec.json](spec.json) is the tool input. CI re-runs it and checks the committed file still matches.

## Brief

> Export the open and overdue customer invoices to CSV for the bookkeeping system: invoice number, customer, issue and due date, amount, currency and status.

## What to look at

- UTF-8 with a byte order mark, so Excel reads it correctly.
- Numbers stay numbers; dates are ISO text.
- Text that starts with =, +, - or @ would be written with a leading apostrophe, so a spreadsheet does not run it as a formula.

## Tool result

8 rows plus a header row, 7 columns, delimiter ",". Header: "Invoice", "Customer", "Issue date", "Due date", "Amount", "Currency", "Status". It must match the column names the person gave, character for character (case, accents, spelling, order).

## Preview

Rendered with LibreOffice at 150 dpi, cropped to the content, the rows as a spreadsheet shows them on open. Excel, PowerPoint and Word may lay text out slightly differently.

![Open invoices, preview 1](preview-1.png)

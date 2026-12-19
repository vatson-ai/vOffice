# Example files

Real Word, PowerPoint, Excel and CSV files made by the eve-office tools. Click a preview for the brief, the spec and every page; click the file name to download it.

- **From a spec:** hand-written specs in [tooling/example-specs.mjs](../../tooling/example-specs.mjs). `pnpm build && pnpm examples` makes them again; CI checks that the committed files still match their specs.
- **From a model:** a model got a short brief as its only user message and wrote the spec itself through the extension (`pnpm examples --live`, run locally). The specs are the model's (a folder README says when one was changed); `pnpm examples --respec` builds the files from them again with the current engine. The folder README notes any defect.

Previews are LibreOffice renders. Office may show text and charts slightly differently.

## From a spec

| Preview | Type | Title | Made by | Files |
|---|---|---|---|---|
| [<img src="budget-vs-actual/preview-1.png" alt="Budget vs actual, Q3 2026" width="220">](budget-vs-actual/README.md) | xlsx | Budget vs actual, Q3 2026 | spec | [budget-vs-actual.xlsx](budget-vs-actual/budget-vs-actual.xlsx) · [folder](budget-vs-actual) |
| [<img src="cash-flow-plan/preview-1.png" alt="Cash flow plan, H1 2027" width="220">](cash-flow-plan/README.md) | xlsx | Cash flow plan, H1 2027 | spec | [cash-flow-plan.xlsx](cash-flow-plan/cash-flow-plan.xlsx) · [folder](cash-flow-plan) |
| [<img src="board-update/preview-4.png" alt="Board update, November 2026" width="220">](board-update/README.md) | pptx | Board update, November 2026 | spec | [board-update.pptx](board-update/board-update.pptx) · [folder](board-update) |
| [<img src="quarterly-update/preview-3.png" alt="Quarterly update, Q3 2026" width="220">](quarterly-update/README.md) | pptx | Quarterly update, Q3 2026 | spec | [quarterly-update.pptx](quarterly-update/quarterly-update.pptx) · [folder](quarterly-update) |
| [<img src="expense-policy/preview-1.png" alt="Expense policy" width="220">](expense-policy/README.md) | docx | Expense policy | spec | [expense-policy.docx](expense-policy/expense-policy.docx) · [folder](expense-policy) |
| [<img src="meeting-minutes/preview-1.png" alt="Management meeting minutes" width="220">](meeting-minutes/README.md) | docx | Management meeting minutes | spec | [meeting-minutes.docx](meeting-minutes/meeting-minutes.docx) · [folder](meeting-minutes) |
| [<img src="invoice-list/preview-1.png" alt="Open invoices" width="220">](invoice-list/README.md) | csv | Open invoices | spec | [invoice-list.csv](invoice-list/invoice-list.csv) · [folder](invoice-list) |

## From a model

| Preview | Type | Title | Made by | Files |
|---|---|---|---|---|
| [<img src="bakery-cash-plan/preview-1.png" alt="Bakery cash plan" width="220">](bakery-cash-plan/README.md) | xlsx | Bakery cash plan | a model, 2026-11-22 | [bakery-cash-plan.xlsx](bakery-cash-plan/bakery-cash-plan.xlsx) · [folder](bakery-cash-plan) |
| [<img src="bike-shop-q3-deck/preview-2.png" alt="Bike shop Q3 results deck" width="220">](bike-shop-q3-deck/README.md) | pptx | Bike shop Q3 results deck | a model, 2026-11-22 | [bike-shop-q3-deck.pptx](bike-shop-q3-deck/bike-shop-q3-deck.pptx) · [folder](bike-shop-q3-deck) |
| [<img src="supplier-payment-policy/preview-1.png" alt="Supplier payment policy" width="220">](supplier-payment-policy/README.md) | docx | Supplier payment policy | a model, 2026-11-22 | [supplier-payment-policy.docx](supplier-payment-policy/supplier-payment-policy.docx) · [folder](supplier-payment-policy) |
| [<img src="open-invoices/preview-1.png" alt="Open invoices" width="220">](open-invoices/README.md) | csv | Open invoices | a model, 2026-11-22 | [open-invoices.csv](open-invoices/open-invoices.csv) · [folder](open-invoices) |

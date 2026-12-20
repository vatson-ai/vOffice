---
"@vatsonai/office-edit": patch
---

Formulas that read an add-in result are right after a workbook edit. LibreOffice cannot compute an add-in, so the edit keeps the result that Excel saved. But a new formula over that cell was computed from the failed value: next to a kept 4200, `=A20+1` was saved as 1. A total over such a cell kept its old result even when another input of it changed. Both are now computed from the kept result. Such an edit takes up to two more LibreOffice runs.

---
"@vatsonai/office-edit": patch
---

Editing a workbook keeps the results that LibreOffice cannot compute. After any edit, formulas with an add-in, LAMBDA, GETPIVOTDATA or a cube function got `#NAME?`, `#VALUE!` or `#REF!` in place of the result that Excel had saved, on sheets the plan did not touch too. Now the saved result stays, the edit warns about it, and the file asks Excel to recalculate when it opens. An error that the edit itself causes is still written and reported. Results that differ only past the 15th digit are no longer rewritten.

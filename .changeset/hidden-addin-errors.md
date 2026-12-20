---
"@vatsonai/office-edit": patch
---

Editing a workbook keeps add-in results that a formula protects with `IFERROR`. After any edit, `=IFERROR(MYADDIN(A1),0)` got the fallback 0 in place of the result that Excel had saved, with no warning, and totals over it changed too. The same happened with `ISERROR`, `COUNT` and `GETPIVOTDATA`. Now these cells and the formulas that read them keep their saved results, and the edit warns about them. All other formulas still update.

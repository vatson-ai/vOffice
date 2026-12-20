---
"@vatsonai/office-compile": patch
---

In an Excel sheet, a remark right of a formula without a number format no longer touches the figure, and the header above such a formula sits right like the figure. This covers formulas that can only give a number, such as `=C2+C3` or `=SUM(C2:C9)`. Before, the print read "12800Plan figures".

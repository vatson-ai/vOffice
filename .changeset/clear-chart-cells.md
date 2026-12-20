---
"@vatsonai/office-compile": patch
---

Keep Excel charts off the cells beside them. Charts are now checked against the real row heights and column widths of the sheet. A chart that would hide filled cells or another chart ends at its own rows and columns instead. When that would make it too small, the review reports the cells it covers. The review no longer warns about cells that a chart does not reach.

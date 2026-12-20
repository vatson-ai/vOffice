---
"@vatsonai/office-spec": patch
---

Report workbook parts outside the sheet grid (past column XFD or row 1048576) as spec errors that name the field. This covers charts, sparklines, column widths, conditional formats, validations, and tables that start inside the grid and end outside it. Before, such a spec passed the check. Then the build crashed, or it wrote a file with ranges that do not exist in Excel.

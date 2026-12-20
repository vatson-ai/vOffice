---
"@vatsonai/office-edit": patch
---

Workbook edits give a dynamic array (`FILTER`, `UNIQUE`) the size of its new result, as Excel does. Before, an edit that left fewer rows saved `#N/A` in the spare cells and in the totals over them. When one row was left, its value was repeated in every cell, so the totals were wrong without a warning. A result that needed more cells lost its last rows. An array never grows over a cell that is in use.

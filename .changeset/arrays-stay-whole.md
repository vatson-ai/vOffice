---
"@vatsonai/office-edit": patch
---

Workbook edits no longer break array formulas and data tables. A row insert or delete that would cut one, or a write over its first cell alone, is now an error that names the cells and says what to do; before, the edit passed and left old numbers as plain values or a second formula inside the array. To replace one, write every cell of it with one `set_range`. The input cell of a data table now follows inserted and deleted rows. An array formula of one cell is filled into new rows as an array formula, and a warning names an array that does not reach the new rows.

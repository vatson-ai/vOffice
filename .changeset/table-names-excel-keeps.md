---
"@vatsonai/office-spec": patch
---

Report table names that the file would lose as spec errors. A table named "Q1", "FY2026", "R2_sales" or "TRUE" passed the check, and then the workbook was saved without the table and with a blank header row. Names used twice by tables, or by a table and a defined name, are errors too; before, they crashed the build. Defined names such as "TRUE" and "R2_sales" get the same error, and the name that the error suggests is now always a valid one.

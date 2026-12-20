---
"@vatsonai/office-edit": patch
---

Workbook edits fill every cell of an array formula, also cells that the file does not contain. Some libraries save only the first cell, and a row inserted into a dynamic array (`FILTER`, `SORT`) starts empty. Before, those cells and their chart points stayed blank beside a total that counted them.

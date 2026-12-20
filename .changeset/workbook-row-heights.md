---
"@vatsonai/office-spec": patch
"@vatsonai/office-compile": patch
---

Set row heights in a workbook with `rows: [{ row, height }]` on a sheet. The height is in points and is a least height: a row still grows to hold its text. Heights move with their rows when the layout adds a title or moves a header. Charts and the print layout use the real heights. The schema now says that `widthCols` and `heightRows` count standard cells of 64 x 20 px.

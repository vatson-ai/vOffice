---
"@vatsonai/office-edit": patch
---

Edits of Word files with merged cells and earlier tracked changes are correct. `add_table_row` after a label that is merged over several rows put the new row under the first of them, so the other rows moved to the new label. Now the row goes under the whole group, and `null` as the first value adds the row to the group. The new row no longer copies a tracked change of another author from the row above it. With `track`, deleted paragraphs, deleted rows and new rows are marked in the order the file format requires, and the author's name keeps characters such as `&`.

---
"@vatsonai/office-edit": patch
---

A workbook edit now refreshes a chart that reads a defined name or a list of ranges. Before, such a chart kept its old numbers, with no warning. When the name has a formula, such as `OFFSET`, or the chart reads whole columns or rows, the saved numbers stay and the edit warns that they can be old.

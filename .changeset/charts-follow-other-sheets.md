---
"@vatsonai/office-edit": patch
---

A workbook edit now refreshes a chart when its numbers depend on an edited cell of another sheet. Before, the cells got their new results but the chart kept the old numbers, with no warning. An edit also no longer empties a chart that reads whole columns of the edited sheet.

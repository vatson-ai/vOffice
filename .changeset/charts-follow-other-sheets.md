---
"@vatsonai/office-edit": patch
---

A workbook edit now refreshes a chart when its numbers depend on an edited cell of another sheet. Before, the cells got their new results but the chart kept the old numbers, with no warning. A chart that reads a defined name or whole columns keeps its saved numbers; before, an edit of that sheet could empty them.

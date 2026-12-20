---
"@vatsonai/office-edit": patch
---

Workbook edits now refresh every cell that an array formula or a data table fills. Before, only the first cell got its new result: the other cells, and the charts over them, kept old numbers beside a correct total. A value written into such a cell is now an error that names the formula, because the next calculation would replace it. A workbook with dynamic arrays also asks Excel to recalculate on open, because the result can take more or fewer cells.

---
"@vatsonai/office-compile": patch
"@vatsonai/office-spec": patch
---

Pie and doughnut charts in Excel files now show the share of each slice in percent, by default with at most 8 slices. Before, they had no labels, and `showValues: true` did nothing. A doughnut hides shares under 3%, because they do not fit on the ring. Set `showValues: false` for a chart without labels.

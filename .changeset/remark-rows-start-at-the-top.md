---
"@vatsonai/office-compile": patch
---

In an Excel row with a long wrapped remark, the short cells now start at the top, beside the first line of the remark. Before, they stood at the bottom edge, beside the last line. A row that sets `valign` to middle or bottom keeps its look, and so do column headers and the figures after a wrapped label. A cell with an indent and a vertical alignment keeps its indent.

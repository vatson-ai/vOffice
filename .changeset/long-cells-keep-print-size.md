---
"@vatsonai/office-compile": patch
---

Keep an Excel sheet at a readable print size when a cell holds a long text. A text alone in its row now wraps over the empty cells to its right, up to the page edge or a chart. A long text with other cells in its row wraps in its own column. Before, the text ran on one line, the whole sheet printed smaller to fit it, and a chart could hide part of it. Titles stay on one line.

---
"@vatsonai/office-edit": patch
---

Edits that only set styles or column widths leave the formula results of a workbook alone. Before, a wider column on one sheet recalculated the whole file, so `TODAY()` and results that LibreOffice works out differently changed on sheets the plan did not name, and a style removed the calculation chain. Such an edit is also faster, because LibreOffice does not start. Formulas without a saved result are still computed.

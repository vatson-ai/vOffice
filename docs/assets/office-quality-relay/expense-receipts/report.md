# Expense policy receipt rules

The USD claim steps now defer to the receipt column. Train or bus travel, hotels, meals while travelling, and software or subscriptions always require a receipt. Office supplies require one only above $25, even though the separate approval limit is $100 per order. The gallery policy retains its six-year receipt retention rule. The EUR scorecard's rule and checklist both allow a receipt or invoice for each item over 25 EUR.

| Policy | Editable candidate | Before | After |
|---|---|---|---|
| USD README sample | [DOCX](../../samples/files/expense-policy.docx) | [Page 1](sample-before.png) | [Page 1](sample-after.png) |
| USD example gallery | [DOCX](../../../../examples/files/expense-policy/expense-policy.docx) | [Page 1](gallery-before.png) | [Page 1](gallery-after.png) |
| EUR scorecard | [DOCX](scorecard-after.docx) | [DOCX](scorecard-before.docx) · [Page 1](scorecard-before.png) | [Page 1](scorecard-after.png) |

Compared each candidate with its own previous version. The editable Word paragraphs, heading styles, numbered and bulleted item levels, table cells and running text matched after accounting for the five receipt wording edits. Normalized PDF text matched on the same basis. All six 150 DPI pages were inspected. Both USD candidates keep the table and nested procedure together, and the EUR candidate keeps the checklist above the approval table. Each candidate remains one page. The EUR approval table still describes its first two tiers as “Up to 500 EUR” and “Up to 5,000 EUR,” which overlap if read literally.

The six comparison downloads and their shared source are byte-identical to the frozen comparison. The public, independent and repository sample source checks passed. ECMA-376 validation found zero errors or warnings in the 61 XML parts across the three candidates. The EUR scorecard passed and reported one rendered and scanned page, four native headings, and seven native list items.

The USD files were rebuilt from hand-written specs through the repository sample and example generators using the workspace compiler and eve tools, respectively. The EUR file was saved by `pnpm scorecard --only en-policy --out <report> --pngs <dir> --files <dir>`. The USD before files are in the same repository locations at `29459e4`. Page images were rendered with managed LibreOfficeDev 26.8.0.0.alpha0 using the documents renderer at 150 DPI. Poppler 26.06.0 checked PDF pagination and text.

# Office scorecard

Hand-written fixtures compiled and rendered with LibreOffice. The automated gate covers package checks and selected rendered text and geometry signals. Full visual review requires a reviewer.

| Brief | Format | Locale | Valid file | Formulas (errors) | Native charts | Text that does not fit | Broken words / off box | Clipped / ### | Language tags | Flat lines / pie gaps / off-centre | Headings / numbering | Weak prose per 1,000 words | Automated gate |
|---|---|---|---|---|---|---|---|---|---|---|---|---|---|
| seeded-tiny-type | workbook | en-US | yes | 0 (0) | 0/0 | 0 | - | 0 / 0 | all match | 0 / - / - | - | 0 (16 words) | pass |
| seeded-whitespace | document | en-US | yes | - | 0/0 | 0 | 0 / - | - | all match | 0 / - / - | 2/2 / 0/0 | 0 (41 words) | pass |
| seeded-alignment | document | en-US | yes | - | 0/0 | 0 | 0 / - | - | all match | 0 / - / - | 1/1 / 0/0 | 0 (19 words) | pass |

## Render coverage and visual review

All PDF pages are rendered at 150 DPI and cross-checked against the PDF text scan. Workbook pages reflect LibreOffice print pagination. Use `--pngs` to save the previews and `--files` to save the editable inputs to the renderer.

Sparse Word pages flag low text coverage for review. A reviewer determines whether whitespace is intentional and checks type size and alignment.

| Brief | PNG pages rendered | PDF pages scanned | Saved PNGs | Editable file | Sparse Word pages |
|---|---|---|---|---|---|
| seeded-tiny-type | 1 | 1 | [1](seeded-tiny-type-1.png) | [seeded-tiny-type.xlsx](seeded-tiny-type.xlsx) | — |
| seeded-whitespace | 3 | 3 | [1](seeded-whitespace-1.png), [2](seeded-whitespace-2.png), [3](seeded-whitespace-3.png) | [seeded-whitespace.docx](seeded-whitespace.docx) | 2, 3 |
| seeded-alignment | 1 | 1 | [1](seeded-alignment-1.png) | [seeded-alignment.docx](seeded-alignment.docx) | — |

### Seeded visual defects to inspect

- **seeded-tiny-type** — On page 1, the approval instruction is set at 6 pt. Verify its readability alongside the two standard-size rows.
- **seeded-whitespace** — Page 2 separates an approval instruction from the surrounding steps and leaves most of the page unused. The sparse-page signal identifies low text coverage. Judge whether the break serves a purpose.
- **seeded-alignment** — On page 1, the second instruction sits against the right margin. Check whether it shares the alignment of the surrounding instructions.

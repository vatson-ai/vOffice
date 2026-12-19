# Word and PowerPoint preview image coverage

The [editable nine-slide deck](seeded.pptx) extends the synthetic workshop inspection fixture. April, May and June have 12, 16 and 20 inspections, for a total of 48. Slide 9 retains its native column chart and the editable caption “June inspections reached 20”. The caption is deliberately shifted left, and the opening words are clipped in the render.

| Preview call | Returned images | Model-facing result |
|---|---|---|
| Deck, first batch | [1](seeded-1.png), [2](seeded-2.png), [3](seeded-3.png), [4](seeded-4.png), [5](seeded-5.png), [6](seeded-6.png) | Six of nine slides, with three omitted in this call. The file estimate flags an error on slide 9 and the preview suggests `pages: "7-9"`. |
| Deck, continuation | [7](seeded-7.png), [8](seeded-8.png), [9](seeded-9.png) | Three of nine slides in this call. Slide 9 shows the clipped caption and the three intact column labels. |
| [Deck with slide 1 hidden](hidden.pptx) | Eight PDF pages, identical to the first deck’s slides 2–9 | Image numbering follows the PDF. Findings keep the original slide numbering and remain file estimates because the page and slide counts differ. |
| [Word fixture](../word-page-repair/seeded.docx) with one image per call | Page 1, then page 2 | The first call suggests `pages: "2"` and reports the sparse last page as a render measurement. Page 2 contains the short “File the record” section. |

All nine slide images and both Word page images were inspected and matched byte for byte on a second run with managed LibreOfficeDev. Package checks covered both editable PowerPoint files, their embedded workbooks and the Word fixture. The ECMA-376 Transitional schema and semantic checks reported zero errors and warnings across 167 XML parts. The shared tools and the eve adapter tests exercised this behavior locally.

Reproduce with `node scripts/office-quality-relay/check-preview-image-coverage.mjs <output-directory>` after building the workspace packages. Set `OFFICE_SOFFICE` and `OFFICE_SOFFICE_PATH` to the managed LibreOffice binary and put Poppler on `PATH`.

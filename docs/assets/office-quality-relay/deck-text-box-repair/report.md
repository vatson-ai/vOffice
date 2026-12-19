# PowerPoint text-box repair

The workshop fixture charts 12 April, 16 May and 20 June inspections. A seeded negative horizontal offset clips the chart takeaway on slide 2. The preview found the off-slide box in the saved file and the clipped word in the LibreOffice render.

| Editable deck | Complete slide renders |
| --- | --- |
| [Seeded deck](seeded.pptx) | [Cover](seeded-1.png) · [Clipped caption](seeded-2.png) · [Editable table rendered](seeded-3.png) |
| [Repaired deck](repaired.pptx) | [Cover](seeded-1.png) · [Restored caption](repaired-2.png) · [Editable table rendered](seeded-3.png) |

The preview identified shape 3 on slide 2. This plan moved the original box into the slide and aligned it with the title. The repaired preview found zero errors and warnings.

```json
{"ops":[{"op":"fit_text_box","slide":2,"shapeId":3}]}
```

Only the horizontal offset in `ppt/slides/slide2.xml` changed. The other 57 package entries matched byte for byte, including the native chart, its embedded workbook and the table slide. Extracted slide text matched exactly. The cover and table renders were pixel-identical. On slide 2, the pixel changes were confined to the caption. Both decks and their embedded workbooks passed schema and semantic validation across 100 XML parts.

The repair handles unrotated standalone text boxes that partly intersect the slide and fit at their current size. It uses an inset on a clipped edge and can match the title's left edge when there is room. Check the repaired copy for overlap. Review used LibreOffice and Poppler. PowerPoint desktop behavior remains unverified.

Reproduce after building the workspace with `node scripts/office-quality-relay/build-deck-text-box-repair.mjs <output-directory>`. Set `OFFICE_SOFFICE` and `OFFICE_SOFFICE_PATH` to the LibreOffice executable and put Poppler on `PATH`.

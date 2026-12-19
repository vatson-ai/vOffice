# Word pagination repair

The workshop handover fixture has a numbered list, an editable ownership table and a footer with a page number. A standalone manual page break pushes the final heading and filing instruction onto page two. LibreOffice and Poppler measured that last page as 90% empty.

| Editable Word file | Complete page renders | Result |
| --- | --- | --- |
| [Seeded handover](seeded.docx) | [Page 1](seeded-1.png) · [Page 2](seeded-2.png) | The filing instruction sits by itself on page two. |
| [Repaired handover](repaired.docx) | [Page 1](repaired-1.png) | The final heading and instruction flow directly after the table. The sparse-page finding clears. |

`preview_file` identified body paragraph 6 as the only standalone break candidate. The repair saved a distinct copy with this `edit_document` plan.

```json
{"ops":[{"op":"remove_page_break","paragraph":6}]}
```

Only `word/document.xml` changed. The other 20 package entries kept their compressed bytes, including the numbering and footer parts. Extracted text matched exactly. Both files passed ECMA-376 schema and semantic validation across 38 XML parts. The three inspected PNGs cover every rendered PDF page at a width of 1,275 pixels.

Candidates come from the Word body, so confirm which break caused the sparse page before editing. The preview lists up to three candidates. The edit accepts a dedicated page-break paragraph and requires a fresh preview after the copy is saved. Review used LibreOffice and Poppler. Microsoft Word pagination remains unverified.

Reproduce the sequence after building the workspace with `node scripts/office-quality-relay/build-word-page-repair.mjs <output-directory>`. Set `OFFICE_SOFFICE` and `OFFICE_SOFFICE_PATH` to the LibreOffice executable and put Poppler on `PATH`.

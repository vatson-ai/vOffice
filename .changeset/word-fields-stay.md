---
"@vatsonai/office-edit": patch
---

Edits of Word files treat a field, such as a cross-reference or a link, as the text it shows. `replace_text` and `add_comment` now find text that runs across a field. A field stays when its text stays, and links keep working when their text changes. Before, `replace_paragraph` deleted the codes of every field in the paragraph, and also symbols and note references. When an edit changes the value of a calculated field, the field becomes plain text so that Word cannot change it back, and the result has a warning. `replace_text` leaves page numbers alone when the text it looks for is only the page number. A tracked deletion now takes the whole field along. `add_comment` names the nearest paragraphs when it does not find the text.

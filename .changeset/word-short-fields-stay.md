---
"@vatsonai/office-edit": patch
---

Edits of Word files now treat a field in the short form (`w:fldSimple`), which some programs write, like any other field. Before, a new value for a cross-reference stayed inside the field, so Word could change it back, text added after the field went into it, and `replace_text` changed page numbers. A tracked deletion left an empty field behind.

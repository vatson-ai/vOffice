# @vatsonai/office-edit

Edit existing `.xlsx`, `.docx` and `.pptx` files with a JSON edit plan. The
parts of the file the plan does not touch stay byte-identical, so a file keeps
its styles, layouts and every part this package does not
know about. Built for agents: plans are zod-validated, a dry run reports the
changes, and an anchor that is not found comes back with the closest matches.

Part of [vOffice](https://github.com/vatson-ai/vOffice#readme).

## Install

```bash
npm i @vatsonai/office-edit
```

## Example

```ts
import { readFile, writeFile } from "node:fs/promises";
import { editWorkbook } from "@vatsonai/office-edit";

const result = await editWorkbook(await readFile("budget.xlsx"), {
  ops: [
    { op: "set_cell", sheet: "Q3", column: "Actual", row: "Marketing", value: 26500 },
    { op: "insert_rows", sheet: "Q3", before: "Travel", values: [["Insurance", 4000, 4100]] },
  ],
});
if (result.ok) await writeFile("budget-edited.xlsx", result.bytes!);
else console.log(result.error, result.candidates); // 'No row labelled "Marketin"', ["Marketing", ...]
```

`editDocument` and `editDeck` work the same way. `outlineWorkbook`,
`outlineDocument` and `outlineDeck` list the anchors a plan can use.

## Operations

**Workbooks** (`editWorkbook`)

- `set_cell`: a value, formula or style patch, by `ref` or by `column` header
  and `row` label. `YYYY-MM-DD` text becomes a date.
- `set_range`: a block of values and formulas from a top-left `ref`.
- `insert_rows`, `delete_rows`: formulas on every sheet, shared formulas,
  ranges, merged cells, defined names, tables, conditional formats, data
  validations, charts, comments and drawings follow. New rows take the formats
  and formulas of the row above. Rows added under the last line of a block, or
  above its total row, join the block; without a total, the result names the
  formulas that leave them out. Deleted references become `#REF!` and are
  reported.
- `add_sheet`: a `SheetSpec` from `@vatsonai/office-spec`, with its styles,
  strings, tables and charts merged into the workbook.
- `rename_sheet`: every formula, name, chart and hyperlink that names it.
- `delete_sheet`: the sheet and the parts only it used; formulas elsewhere that
  read it become `#REF!` and names that pointed at it go, both reported.
- `set_column_width`: width in characters for a column or a range.
- After the ops, formulas are recalculated with LibreOffice when it is
  installed and only the cached values are copied back; otherwise the file asks
  Excel to recalculate on open. A formula that LibreOffice cannot compute (an
  add-in, LAMBDA, a cube function) keeps the result it had, with a warning,
  also when `IFERROR` hides the failure. Formulas that read such a cell are
  computed from the kept result.
  Chart caches over edited sheets are refreshed. A chart that reads whole
  columns or a name with a formula keeps its saved numbers, with a warning.
  A plan that only sets styles or column widths changes no value, so the saved
  results stay as they are.

**Documents** (`editDocument`)

- `replace_text` across split runs; only the part that differs changes, so
  the rest keeps its formatting; `all`, `matchCase`, `within` a section.
- `fill_placeholders`: `{{Name}}`, `[[Name]]` in the body, tables, headers and
  footers.
- `insert_blocks`: `DocumentSpec` blocks (headings, paragraphs, lists, tables,
  page breaks) before or after a paragraph or at the end of a section, in the
  document's own heading styles, numbering and table style. A list next to a
  list of the same kind continues its numbering.
- `delete_section`, `delete_paragraph`, `replace_paragraph` (with plain text,
  only the words that differ change).
- `add_table_row`: a row under the row whose first cell has the given text, in
  that row's look. After a label merged over several rows it goes under all of
  them; `null` as the first value adds the row to the merged label.
- `add_comment`: a comment on a piece of text.
- `track: { author }` records every op as tracked changes, word by word.

**Decks** (`editDeck`)

- `replace_text`, `set_text` on a placeholder or shape, keeping formatting and
  paragraph levels.
- `add_slide`: a `DeckSpec` slide. In a deck made by the deck compiler, every
  kind is drawn as in a new deck, in the deck's colours, fonts, footer and
  slide numbers; in other decks it goes on the deck's own layouts (never a
  cover layout for content), and kinds that become a list are reported.
- `set_table_cell`, `set_notes`: one table cell, the speaker notes.
- `delete_slide`, `move_slide`: relationships, notes, sections and unused
  parts follow.
- `update_chart`: categories and series, with the caches and the embedded
  workbook.

## Limits

No column insert or delete. Tracked changes in Word only. Scatter and bubble
charts cannot be updated, and `imageText` slides cannot be added. Encrypted and
legacy binary files are rejected.

# @vatsonai/office-edit

## 0.3.3

### Patch Changes

- Updated dependencies [20f0f98]
  - @vatsonai/office-compile@0.3.3
  - @vatsonai/office-render@0.3.3
  - @vatsonai/office-spec@0.3.3

## 0.3.2

### Patch Changes

- aff312d: Report bounded Word and PowerPoint review summaries and offer a targeted edit for a partially clipped PowerPoint text box. The edit moves the existing box inside the slide at its current size.
- 93dbc1e: Review a rendered Word file for sparse pages and remove a confirmed standalone manual page break with an edit plan that preserves surrounding content.
- Name the product vOffice in the package READMEs. Package names, imports and repository links stay the same.
- Updated dependencies [aff312d]
- Updated dependencies [bc67d8e]
- Updated dependencies [c8f2efc]
- Updated dependencies [aff312d]
- Updated dependencies
- Updated dependencies [f292609]
  - @vatsonai/office-render@0.3.2
  - @vatsonai/office-compile@0.3.2
  - @vatsonai/office-spec@0.3.2

## 0.3.1

### Patch Changes

- Updated dependencies
  - @vatsonai/office-compile@0.3.1
  - @vatsonai/office-spec@0.3.1
  - @vatsonai/office-render@0.3.1

## 0.3.0

### Minor Changes

- 90badee: `add_slide` in a deck made by `create_deck` now makes the slide with the deck engine, in the deck's colours, fonts, footer and slide numbers: cards, timeline, KPIs, decision, comparison, quote and image slides keep their own look, and a chart takes the deck's colours. In other decks a content slide never goes on the cover or section layout or a dark one, and a slide kind that goes in as a list says so in the result.
- 90badee: Two new deck edit ops. `set_notes` replaces a slide's speaker notes, or adds notes to a slide that has none. `set_table_cell` sets the text of one table cell, found by row number or first-cell text and by column number or header, and keeps the cell's formatting.
- 90badee: Two new document edit ops. `add_table_row` adds a row under the row whose first cell has the given text; the new row takes that row's borders, shading and fonts, and is a tracked insertion with `track`. `add_comment` leaves a comment on a piece of text, as a reviewer does in Word, with its author, initials and date.
- 90badee: Finer replacements and redlines. `replace_text` changes only the part of a match that differs from the replacement, so text that stays keeps its own formatting ("8:00 am" in bold and plain to "5:00 am" keeps "5:00" bold). With `track`, the change grows to whole words: "30 days" to "14 days" marks "30" deleted and "14" inserted, not the whole phrase. `replace_paragraph` with plain text replaces only the words that change; with `track`, a reviewer sees only those words marked. A rewrite that keeps less than 40% of the words is still one replacement.
- 90badee: Three new workbook edit ops. `set_range` writes a block of values and formulas from a top-left cell in one op (24 months of figures no longer take 24 ops). `set_column_width` sets the width of a column or a range of columns. `delete_sheet` removes a sheet and the parts only it used; formulas elsewhere that read it show `#REF!` and names that pointed at it are removed, and the result says so. The last visible sheet cannot be deleted.
- 867f634: The edit plan schemas now use zod 4 (^4.6.7) instead of zod 3. This fixes GHSA-mrhx-c7xc-m3w5 (CVE-2023-54404): zod before 4.6.6 can run out of memory while it validates an oversized array or record that has a size limit. There is no fix for zod 3.

  Migration: `WorkbookEditPlanSchema`, `DocumentEditPlanSchema` and `DeckEditPlanSchema` are zod 4 schemas, and `parsePlan` takes a zod 4 schema. If you extend or compose them, use zod 4 in that code. A plan that was valid before is valid now, with two exceptions in `track.date`. zod 4 refuses a time without seconds, such as `2020-01-01T06:15Z`: add the seconds (`2020-01-01T06:15:00Z`). It also refuses an offset without a colon or without minutes, such as `+0530` or `+05`: write it as `+05:30` or `+05:00`. Fix these before you upgrade; until then `editDocument` returns a failure and leaves the file as it was.

  The failure text keeps its shape ("The edit plan is not valid: <path>: <message>"). Messages from zod itself use zod 4 wording, for example "Invalid input: expected string, received undefined" in place of "Required".

### Patch Changes

- 90badee: `insert_rows` right under the last line of a block, or right above its total row, now adds the new rows to the block: the total (`SUM(B3:B6)` becomes `SUM(B3:B7)`), a table without a totals row, charts, conditional formats and defined names over the block take them in, as when the rows go in inside the block. A running sum over its own rows and merged cells keep their size. When no total or table is under the new rows, the result warns about every formula whose range stops just above them.
- 90badee: `insert_blocks` with a list next to a list of the same kind (numbered or bullets) continues that list: same numbering, level and paragraph style, so a clause inserted after 3.3 becomes 3.4 instead of starting again at "a." or "1.". Lists numbered by their paragraph style are followed too. `restart: true` still starts a new list.
- 0876e6c: The repository moved to https://github.com/vatson-ai/agent-office. The `repository`, `homepage` and `bugs` fields point there, and the MCP Registry name of the server (`mcpName` in the MCP package) moved with it.
- 0876e6c: Formula injection: `edit_workbook` writes a `value` that starts with `=` as text, as `create_workbook` already did; only `formula` makes a formula. A formula with a `|` outside quotes (a link that starts another program) is refused when a workbook is made or edited.
- Updated dependencies [ebf3ff7]
- Updated dependencies [ebf3ff7]
- Updated dependencies [08ca90d]
- Updated dependencies [fa11234]
- Updated dependencies [08ca90d]
- Updated dependencies [ebf3ff7]
- Updated dependencies [867f634]
- Updated dependencies [76307f2]
- Updated dependencies [0876e6c]
- Updated dependencies [ebf3ff7]
- Updated dependencies [0876e6c]
- Updated dependencies [ebf3ff7]
- Updated dependencies [867f634]
  - @vatsonai/office-compile@0.3.0
  - @vatsonai/office-spec@0.3.0
  - @vatsonai/office-render@0.3.0

## 0.2.0

### Patch Changes

- Updated dependencies
- Updated dependencies
  - @vatsonai/office-render@0.2.0
  - @vatsonai/office-spec@0.2.0
  - @vatsonai/office-compile@0.2.0

## 0.1.0

### Minor Changes

- First public release, 0.1.0.

  - `@vatsonai/office-spec`: zod schemas for `WorkbookSpec`, `DeckSpec` and `DocumentSpec`, with parse, normalise, spec checks, design rules, locale conventions and the `[[placeholder]]` mark.
  - `@vatsonai/office-compile`: `WorkbookSpec` to `.xlsx` (live formulas, tables, named ranges, conditional formats, validation, native charts, formula results from LibreOffice or IronCalc), `DeckSpec` to `.pptx` (slide kinds from title to closing, native charts, a theme), `DocumentSpec` to `.docx` (heading styles, Word numbering, clause lists, tables, images, a table of contents, footnotes, comments, tracked changes, sections), rows to `.csv` (formula-injection guard), templates for all three formats, review findings, and no program name in the file metadata (provenance properties only when asked for).
  - `@vatsonai/office-render`: layout preview with findings (levels 1, 1.5 and 2), PDF export (LibreOffice, or slides drawn as images), recalculation and package validation, with headless LibreOffice and Poppler when they are installed.
  - `@vatsonai/office-read`: `.docx`, `.xlsx`, `.pptx` and `.csv` to text, with size caps, a zip-bomb guard and a mark on hidden content.
  - `@vatsonai/office-style`: the style of a `.docx`, `.pptx` or `.xlsx` as a profile, plain rules and a writing check.
  - `@vatsonai/office-edit`: edit an existing `.xlsx`, `.docx` or `.pptx` with a validated plan; the parts you do not touch stay byte-identical.
  - `@vatsonai/office-tools`: the framework-free core of the eleven tools (`create_workbook`, `create_deck`, `create_document`, `write_csv`, `read_text`, `preview_file`, `extract_style`, `export_pdf`, `edit_workbook`, `edit_document`, `edit_deck`) over a `ToolHost`, with the input schemas, the model text and the `office-files` guidance.
  - `@vatsonai/eve-office`: an eve extension with the eleven tools and the `office-files` skill. Made files go to the session sandbox under `office/`. Config: `locale`, `maxReadChars`, `markHidden`, `recalc`, `provenance`.
  - `@vatsonai/office-mcp`: an MCP server with the eleven tools, the `office-files` prompt and the made files as resources, over stdio (`npx @vatsonai/office-mcp`) and Streamable HTTP.
  - `@vatsonai/ai-sdk-office`: AI SDK tools (`officeTools()`, `officeSystemPrompt`) for `ai` 6 and 7.

### Patch Changes

- Updated dependencies
  - @vatsonai/office-spec@0.1.0
  - @vatsonai/office-compile@0.1.0
  - @vatsonai/office-render@0.1.0

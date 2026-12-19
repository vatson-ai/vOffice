# @vatsonai/office-spec

## 0.3.3

No changes in this release.

## 0.3.2

### Patch Changes

- bc67d8e: Add opt-in Word design controls for body, title and heading typography, paragraph and heading spacing, title alignment and rules, and per-edge page margins.
- Name the product vOffice in the package READMEs. Package names, imports and repository links stay the same.

## 0.3.1

## 0.3.0

### Minor Changes

- 08ca90d: Decks:

  - A chart with a second value axis formats each axis on its own. Use `secondaryNumFmt` for the rate, for example `0%` beside amounts in `#,##0`. Without it, a second series that reads as shares gets `0%`. A percent format over amounts is now a warning.
  - `color` on a chart series keeps a brand colour.
  - The deck's colours and fonts are written into the theme, so new shapes, charts and slides made in PowerPoint match the deck.
  - Title and closing slides carry a real title placeholder, for accessibility checks, the outline view and edits.
  - Table columns are never narrower than their longest word, including the bold header, so a word no longer breaks inside itself.
  - `numbered: false` on a cards slide drops the number badges, for cards that are not a ranking (team members, options).
  - A waterfall with `showValues` labels its bars, never the invisible base, and shows falls with a minus.
  - The section-slide finding now fires above ten slides, as the guide says.
  - With a template:
    - The spec's footer replaces the template's own footer line.
    - Slide numbers stay when a layout has no slide-number placeholder.
    - Cover text shows in a light colour on a dark cover when the template's text colour would not read there.
    - The contrast finding (D4) no longer reports the template's own colours, which the spec cannot change.

- 08ca90d: Documents:

  - `"\n"` in any text is a line break, for address blocks, sender blocks and signatures.
  - `titleStyle`:
    - `"block"` (the default) puts the title and subtitle at the top of page 1.
    - `"cover"` puts them on a title page of their own, with no header or footer.
    - `"none"` shows no title, for letters and memos.
  - `header: false` on a table makes a layout table with no header row and no rules, for To/From blocks, parties and signatures.
  - `widths` sets column widths in percent.
  - Runs take `link` (a hyperlink) and `underline`.
  - A top-level clause that is a short title over its sub-clauses ("6. General" over 6.1) is bold and stays on the same page as them.
  - A document with a contents table no longer tells Word to update fields on open. The page numbers are already written in, and the prompt asked readers about fields "that may refer to other files".

- 867f634: The spec schemas now use zod 4 (^4.6.7) instead of zod 3. This fixes GHSA-mrhx-c7xc-m3w5 (CVE-2023-54404): zod before 4.6.6 can run out of memory while it validates an oversized array or record that has a size limit. There is no fix for zod 3.

  Stored specs parse to the same result as before, defaults included.

  Migration: if you build on the exported schemas (`WorkbookSpecSchema.extend(...)`, `.pick`, putting `DeckSpecSchema` inside your own `z.object`), use zod 4 in that code. A zod 3 schema cannot be mixed into a zod 4 one. `formatPath` now takes `PropertyKey[]`, the path type of zod 4 issues.

  Error text: messages the spec sets itself (for example "Excel sheet names are at most 31 characters") are unchanged. zod's own messages now use zod 4 wording, for example "Invalid input: expected string, received undefined" in place of "Required", and 'Unrecognized key: "foo"' in place of "Unrecognized key(s) in object: 'foo'". If your code matches those strings, match the new text or the issue `code` instead.

### Patch Changes

- ebf3ff7: The `numFmt` field describes its presets, including `currency:USD:0` for whole amounts. Plans, budgets and P&L lines no longer need to show cents.
- 867f634: Table formula checks find `[@x]` and `[@[x]]` references in linear time. A long formula from a model can no longer make the check slow.
- 0876e6c: The repository moved to https://github.com/vatson-ai/agent-office. The `repository`, `homepage` and `bugs` fields point there, and the MCP Registry name of the server (`mcpName` in the MCP package) moved with it.
- ebf3ff7: Table formulas with `[@Col]` or `[@[Col name]]` are written in the form the file format stores, `Table[[#This Row],[Col]]`. Before, LibreOffice showed Err:507 in every row and every formula that read the column. Without LibreOffice, the built-in evaluator now computes these formulas too. `T[[Col]]` in a formula no longer counts as a placeholder, and `"[@x]"` inside quotes is no longer checked as a column name.
- 0876e6c: Formula injection: `edit_workbook` writes a `value` that starts with `=` as text, as `create_workbook` already did; only `formula` makes a formula. A formula with a `|` outside quotes (a link that starts another program) is refused when a workbook is made or edited.

## 0.2.0

### Minor Changes

- A cleaner default look. Calibri is the default font everywhere (Carlito in LibreOffice). Charts have no tick marks or border, a hairline grid, a calm title and value labels when there are few points (`showValues` overrides). Workbook report sheets hide the cell grid, freeze a long table's header and print centred. Document and deck tables are ruled between rows only. Documents use a larger type scale.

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

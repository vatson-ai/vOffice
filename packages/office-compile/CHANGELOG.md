# @vatsonai/office-compile

## 0.3.3

### Patch Changes

- 20f0f98: Update the file writers: `docx` 9.17.0, `wasm-xlsxwriter` 0.13.3 and the bundled `image-size` 2.4.
- @vatsonai/office-read@0.3.3
  - @vatsonai/office-render@0.3.3
  - @vatsonai/office-spec@0.3.3
  - @vatsonai/office-style@0.3.3

## 0.3.2

### Patch Changes

- bc67d8e: Add opt-in Word design controls for body, title and heading typography, paragraph and heading spacing, title alignment and rules, and per-edge page margins.
- c8f2efc: Improve editable Word tables with 11 pt data cells, widths that account for cell padding, and pagination that lets tall tables and oversized rows flow. Keep headers repeating and reduce the spacer after captionless tables.
- Name the product vOffice in the package READMEs. Package names, imports and repository links stay the same.
- Updated dependencies [aff312d]
- Updated dependencies [bc67d8e]
- Updated dependencies [aff312d]
- Updated dependencies
- Updated dependencies [f292609]
  - @vatsonai/office-render@0.3.2
  - @vatsonai/office-spec@0.3.2
  - @vatsonai/office-read@0.3.2
  - @vatsonai/office-style@0.3.2

## 0.3.1

### Patch Changes

- Bundle the deck compiler with the fixed image-size parser. The repository-only pnpm override did not reach npm consumers, who still installed image-size 1.2.1 through pptxgenjs. The published compiler now contains the patched parser and its licence; public APIs stay unchanged.
  - @vatsonai/office-spec@0.3.1
  - @vatsonai/office-render@0.3.1
  - @vatsonai/office-read@0.3.1
  - @vatsonai/office-style@0.3.1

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

### Patch Changes

- ebf3ff7: Workbook charts: date categories show the cells' date format (`Jan 27`) instead of serial numbers (`46388`). Line charts draw straight lines between points, because LibreOffice drew them smoothed. Category labels sit at the bottom of the plot instead of on the zero line when values go negative.
- fa11234: Dependency updates: `@ironcalc/nodejs` 0.9 (formula results when LibreOffice is not installed), `docx` 9.16, `wasm-xlsxwriter` 0.13.2 and the MCP SDK 2.5. No change to tool inputs or results.
- ebf3ff7: Formulas that return arrays (XLOOKUP, FILTER, UNIQUE, SORT, SEQUENCE and others) keep their cell's number format, and their computed results are written into the file. Before, these cells showed 0 in viewers that do not calculate and in the tool's computed values. When a formula spills into several cells (`SORT`, `UNIQUE`, `FILTER` as the outer function), the result says that Excel fills the neighbouring cells when it opens the file.
- 0876e6c: The repository moved to https://github.com/vatson-ai/agent-office. The `repository`, `homepage` and `bugs` fields point there, and the MCP Registry name of the server (`mcpName` in the MCP package) moved with it.
- ebf3ff7: Table formulas with `[@Col]` or `[@[Col name]]` are written in the form the file format stores, `Table[[#This Row],[Col]]`. Before, LibreOffice showed Err:507 in every row and every formula that read the column. Without LibreOffice, the built-in evaluator now computes these formulas too. `T[[Col]]` in a formula no longer counts as a placeholder, and `"[@x]"` inside quotes is no longer checked as a column name.
- ebf3ff7: Fewer false warnings on workbooks. W2 no longer takes a period count for a hard-coded figure: an exponent (`(1+g)^11`) or a period or position argument (`IPMT(r,11,n,pv)`, `EDATE(d,11)`, `CUMIPMT(...,13,24,0)`). Rates and amounts are still found. W8 no longer warns about a chart of a whole total row over time, such as closing cash by month. It still warns when a total sits among the lines it sums.
- Updated dependencies [ebf3ff7]
- Updated dependencies [08ca90d]
- Updated dependencies [08ca90d]
- Updated dependencies [867f634]
- Updated dependencies [fa11234]
- Updated dependencies [76307f2]
- Updated dependencies [76307f2]
- Updated dependencies [0876e6c]
- Updated dependencies [ebf3ff7]
- Updated dependencies [0876e6c]
- Updated dependencies [867f634]
- Updated dependencies [867f634]
  - @vatsonai/office-spec@0.3.0
  - @vatsonai/office-read@0.3.0
  - @vatsonai/office-style@0.3.0
  - @vatsonai/office-render@0.3.0

## 0.2.0

### Minor Changes

- A cleaner default look. Calibri is the default font everywhere (Carlito in LibreOffice). Charts have no tick marks or border, a hairline grid, a calm title and value labels when there are few points (`showValues` overrides). Workbook report sheets hide the cell grid, freeze a long table's header and print centred. Document and deck tables are ruled between rows only. Documents use a larger type scale.

### Patch Changes

- Updated dependencies
- Updated dependencies
  - @vatsonai/office-render@0.2.0
  - @vatsonai/office-spec@0.2.0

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
  - @vatsonai/office-render@0.1.0
  - @vatsonai/office-read@0.1.0
  - @vatsonai/office-style@0.1.0

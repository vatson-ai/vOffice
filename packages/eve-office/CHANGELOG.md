# @vatsonai/eve-office

## 0.3.3

### Patch Changes

- Dependency updates: `wasm-xlsxwriter` 0.13.2 to 0.13.3.
- Updated dependencies [20f0f98]
  - @vatsonai/office-compile@0.3.3
  - @vatsonai/office-edit@0.3.3
  - @vatsonai/office-read@0.3.3
  - @vatsonai/office-render@0.3.3
  - @vatsonai/office-spec@0.3.3
  - @vatsonai/office-style@0.3.3
  - @vatsonai/office-tools@0.3.3

## 0.3.2

### Patch Changes

- aff312d: Report bounded Word and PowerPoint review summaries and offer a targeted edit for a partially clipped PowerPoint text box. The edit moves the existing box inside the slide at its current size.
- aff312d: Report image coverage and suggest the next range for Word and PowerPoint previews. Label automated measurement sources separately from the images available for review.
- Name the product vOffice in the package READMEs. Package names, imports and repository links stay the same.
- f292609: Report the default print layout of each visible Excel sheet in level 2 previews: the printed pages with their cell ranges, a warning when a sheet's columns need more than one page width, and a warning when a chart is cut across printed pages.
- Updated dependencies [aff312d]
- Updated dependencies [bc67d8e]
- Updated dependencies [c8f2efc]
- Updated dependencies [aff312d]
- Updated dependencies [aff312d]
- Updated dependencies [93dbc1e]
- Updated dependencies
- Updated dependencies [f292609]
  - @vatsonai/office-render@0.3.2
  - @vatsonai/office-tools@0.3.2
  - @vatsonai/office-compile@0.3.2
  - @vatsonai/office-spec@0.3.2
  - @vatsonai/office-edit@0.3.2
  - @vatsonai/office-read@0.3.2
  - @vatsonai/office-style@0.3.2

## 0.3.1

### Patch Changes

- Updated dependencies
  - @vatsonai/office-compile@0.3.1
  - @vatsonai/office-spec@0.3.1
  - @vatsonai/office-render@0.3.1
  - @vatsonai/office-read@0.3.1
  - @vatsonai/office-style@0.3.1
  - @vatsonai/office-edit@0.3.1
  - @vatsonai/office-tools@0.3.1

## 0.3.0

### Minor Changes

- 76307f2: Reading a reviewed Word file keeps the review. Tracked changes read as changes, `{+inserted+}` and `[-deleted-]`, never as already accepted. A line at the end says who made them. Comments read where they are anchored: `[Comment #3 by Ana (resolved) on "the text it marks": what it says; reply by Ben: ...]`. List items carry the number Word shows ("2.1", "(a)", "III."), worked out from the level text, start values, paragraph styles and list counters. Headings start with `#` marks. `readText(bytes, { changes: "accepted" })` reads the text as if every change were accepted.

  Workbooks: numbers print as their number format shows them (`$2,321,202`, `(1,234.50)`, `1.5M`), not as the stored value. `readText(bytes, { cells: true })` and `read_text` with `formulas: true` show each value with its cell reference and each formula next to its result (`B6: =SUM(B2:B5) -> 1,200`). Shared formulas get their own references. Total rows are marked, and a total whose range stops short of the row above says which rows it leaves out.

  Decks: a chart reads as one line with its type, title, categories and series values.

- 867f634: The extension's config schema and tool schemas now use zod 4 (^4.6.7) instead of zod 3. This fixes GHSA-mrhx-c7xc-m3w5 (CVE-2023-54404): zod before 4.6.6 can run out of memory while it validates an oversized array or record that has a size limit. There is no fix for zod 3.

  Migration: agents mount the extension as before, and the config keys and defaults are unchanged (`locale`, `maxReadChars`, `markHidden`, `recalc`, `provenance`). If you read `configSchema` in your own code, treat it as a zod 4 schema.

### Patch Changes

- fa11234: Dependency updates: `@ironcalc/nodejs` 0.9 (formula results when LibreOffice is not installed), `docx` 9.16, `wasm-xlsxwriter` 0.13.2 and the MCP SDK 2.5. No change to tool inputs or results.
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

- 0876e6c: The repository moved to https://github.com/vatson-ai/agent-office. The `repository`, `homepage` and `bugs` fields point there, and the MCP Registry name of the server (`mcpName` in the MCP package) moved with it.
- Updated dependencies [ebf3ff7]
- Updated dependencies [ebf3ff7]
- Updated dependencies [ebf3ff7]
- Updated dependencies [08ca90d]
- Updated dependencies [fa11234]
- Updated dependencies [08ca90d]
- Updated dependencies [ebf3ff7]
- Updated dependencies [90badee]
- Updated dependencies [90badee]
- Updated dependencies [90badee]
- Updated dependencies [90badee]
- Updated dependencies [90badee]
- Updated dependencies [90badee]
- Updated dependencies [90badee]
- Updated dependencies [90badee]
- Updated dependencies [867f634]
- Updated dependencies [0876e6c]
- Updated dependencies [d684890]
- Updated dependencies [86af4d3]
- Updated dependencies [fa11234]
- Updated dependencies [76307f2]
- Updated dependencies [76307f2]
- Updated dependencies [0876e6c]
- Updated dependencies [ebf3ff7]
- Updated dependencies [0876e6c]
- Updated dependencies [ebf3ff7]
- Updated dependencies [867f634]
- Updated dependencies [867f634]
- Updated dependencies [867f634]
- Updated dependencies [867f634]
  - @vatsonai/office-compile@0.3.0
  - @vatsonai/office-tools@0.3.0
  - @vatsonai/office-spec@0.3.0
  - @vatsonai/office-edit@0.3.0
  - @vatsonai/office-read@0.3.0
  - @vatsonai/office-style@0.3.0
  - @vatsonai/office-render@0.3.0

## 0.2.0

### Minor Changes

- The preview install adds `fonts-crosextra-carlito`, so Calibri files render with matching widths on Linux. The page estimate uses Calibri's taller line.

### Patch Changes

- Updated dependencies
- Updated dependencies
- Updated dependencies
  - @vatsonai/office-render@0.2.0
  - @vatsonai/office-spec@0.2.0
  - @vatsonai/office-compile@0.2.0
  - @vatsonai/office-tools@0.2.0
  - @vatsonai/office-edit@0.2.0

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
  - @vatsonai/office-read@0.1.0
  - @vatsonai/office-style@0.1.0
  - @vatsonai/office-edit@0.1.0
  - @vatsonai/office-tools@0.1.0

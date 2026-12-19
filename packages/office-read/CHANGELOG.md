# @vatsonai/office-read

## 0.3.3

No changes in this release.

## 0.3.2

### Patch Changes

- Name the product vOffice in the package READMEs. Package names, imports and repository links stay the same.

## 0.3.1

## 0.3.0

### Minor Changes

- 76307f2: Reading a reviewed Word file keeps the review. Tracked changes read as changes, `{+inserted+}` and `[-deleted-]`, never as already accepted. A line at the end says who made them. Comments read where they are anchored: `[Comment #3 by Ana (resolved) on "the text it marks": what it says; reply by Ben: ...]`. List items carry the number Word shows ("2.1", "(a)", "III."), worked out from the level text, start values, paragraph styles and list counters. Headings start with `#` marks. `readText(bytes, { changes: "accepted" })` reads the text as if every change were accepted.

  Workbooks: numbers print as their number format shows them (`$2,321,202`, `(1,234.50)`, `1.5M`), not as the stored value. `readText(bytes, { cells: true })` and `read_text` with `formulas: true` show each value with its cell reference and each formula next to its result (`B6: =SUM(B2:B5) -> 1,200`). Shared formulas get their own references. Total rows are marked, and a total whose range stops short of the row above says which rows it leaves out.

  Decks: a chart reads as one line with its type, title, categories and series values.

### Patch Changes

- fa11234: All ten packages now share one version. `@vatsonai/office-read` and `@vatsonai/office-style` move up to the same version as the others in this release.
- 0876e6c: The repository moved to https://github.com/vatson-ai/agent-office. The `repository`, `homepage` and `bugs` fields point there, and the MCP Registry name of the server (`mcpName` in the MCP package) moved with it.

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

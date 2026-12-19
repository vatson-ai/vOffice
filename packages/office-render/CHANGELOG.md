# @vatsonai/office-render

## 0.3.3

No changes in this release.

## 0.3.2

### Patch Changes

- aff312d: Flag broken Excel chart series bindings separately from stale or missing saved numeric points, including when a PDF render refreshes the chart. Read SpreadsheetML parts with explicit namespace prefixes.
- aff312d: Report image coverage and suggest the next range for Word and PowerPoint previews. Label automated measurement sources separately from the images available for review.
- Name the product vOffice in the package READMEs. Package names, imports and repository links stay the same.
- f292609: Report the default print layout of each visible Excel sheet in level 2 previews: the printed pages with their cell ranges, a warning when a sheet's columns need more than one page width, and a warning when a chart is cut across printed pages.

## 0.3.1

## 0.3.0

### Minor Changes

- 76307f2: Previews of documents measure each section on its own page size: a wide table in a landscape section no longer reads as too wide, and each new section starts a new page in the page count. A title page that ends with a page break is a cover, not a near-empty page.

  Previews of a file another program saved (it names that program; files the create tools make do not) report `origin: "given"`. The result never says to call a create tool again for it, and layout findings no edit can change (column widths, page flow, design choices) come as info. On decks, a line with a few bold labels is measured with only those runs at bold width, so it no longer reads as two lines and overflows its box. Slide number, date and footer boxes are not checked for overflow.

### Patch Changes

- 0876e6c: The repository moved to https://github.com/vatson-ai/agent-office. The `repository`, `homepage` and `bugs` fields point there, and the MCP Registry name of the server (`mcpName` in the MCP package) moved with it.

## 0.2.0

### Minor Changes

- The preview install adds `fonts-crosextra-carlito`, so Calibri files render with matching widths on Linux. The page estimate uses Calibri's taller line.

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

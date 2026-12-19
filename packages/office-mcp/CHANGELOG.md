# @vatsonai/office-mcp

## 0.3.3

### Patch Changes

- @vatsonai/office-tools@0.3.3

## 0.3.2

### Patch Changes

- Name the product vOffice in the package READMEs. Package names, imports and repository links stay the same.
- Updated dependencies [aff312d]
- Updated dependencies [aff312d]
- Updated dependencies [aff312d]
- Updated dependencies [93dbc1e]
- Updated dependencies
- Updated dependencies [f292609]
  - @vatsonai/office-tools@0.3.2

## 0.3.1

### Patch Changes

- @vatsonai/office-tools@0.3.1

## 0.3.0

### Minor Changes

- 0876e6c: `preview_file` in the MCP server draws pages with LibreOffice on the same machine when it is installed (level 2), as `export_pdf` already did. `--render never` (option `render: "never"`) turns it off. `folderHost` takes `localRender`; the local render gets the file's bytes, never its path. The level 1.5 note no longer says "slides" for a document.
- d684890: Playbooks for common jobs: a financial model, a data analysis, a tracker, a report or proposal, a letter or memo, a contract and its redline, a pitch deck, a business review, and changing a workbook, document or deck the person gave you. Each gives the steps and checks for the job and a complete example call; the tests build every example with no findings and apply every example edit.

  - `officePlaybooks()` and `playbookMarkdown()` in `@vatsonai/office-tools`; `officeSkills()` now returns each skill's `files`, the playbooks in `references/`.
  - The MCP server offers each playbook as a prompt, `office-playbook-<name>`, and a resource, `office://playbooks/<name>`.

- 76307f2: Reading a reviewed Word file keeps the review. Tracked changes read as changes, `{+inserted+}` and `[-deleted-]`, never as already accepted. A line at the end says who made them. Comments read where they are anchored: `[Comment #3 by Ana (resolved) on "the text it marks": what it says; reply by Ben: ...]`. List items carry the number Word shows ("2.1", "(a)", "III."), worked out from the level text, start values, paragraph styles and list counters. Headings start with `#` marks. `readText(bytes, { changes: "accepted" })` reads the text as if every change were accepted.

  Workbooks: numbers print as their number format shows them (`$2,321,202`, `(1,234.50)`, `1.5M`), not as the stored value. `readText(bytes, { cells: true })` and `read_text` with `formulas: true` show each value with its cell reference and each formula next to its result (`B6: =SUM(B2:B5) -> 1,200`). Shared formulas get their own references. Total rows are marked, and a total whose range stops short of the row above says which rows it leaves out.

  Decks: a chart reads as one line with its type, title, categories and series values.

- 867f634: The server now uses zod 4 (^4.6.7) instead of zod 3, and no longer depends on zod-to-json-schema: the JSON Schema in tools/list comes from zod's own `z.toJSONSchema`. This fixes GHSA-mrhx-c7xc-m3w5 (CVE-2023-54404): zod before 4.6.6 can run out of memory while it validates an oversized array or record that has a size limit. There is no fix for zod 3.

  Migration: nothing to change for MCP clients. Input schemas are still JSON Schema draft-07 and every object still has `additionalProperties: false`. Shared parts are now written out in place instead of as `$ref` pointers into other properties, so each schema reads on its own. When a tool call fails validation, the error text uses zod 4 wording for zod's own messages.

### Patch Changes

- fa11234: Dependency updates: `@ironcalc/nodejs` 0.9 (formula results when LibreOffice is not installed), `docx` 9.16, `wasm-xlsxwriter` 0.13.2 and the MCP SDK 2.5. No change to tool inputs or results.
- 90badee: The `edit_workbook`, `edit_document` and `edit_deck` descriptions name the new edit ops (fill a block of cells, delete a sheet, set column widths, add a table row, leave a comment, set a table cell, set speaker notes) and say that redlines are marked word by word.
- 867f634: Reading a file through the `office://output/{filename}` resource now has the same 50 MiB cap as the tools: a larger file in the output folder is refused before it is read.
- 0876e6c: The repository moved to https://github.com/vatson-ai/agent-office. The `repository`, `homepage` and `bugs` fields point there, and the MCP Registry name of the server (`mcpName` in the MCP package) moved with it.
- Updated dependencies [ebf3ff7]
- Updated dependencies [08ca90d]
- Updated dependencies [fa11234]
- Updated dependencies [08ca90d]
- Updated dependencies [ebf3ff7]
- Updated dependencies [90badee]
- Updated dependencies [0876e6c]
- Updated dependencies [d684890]
- Updated dependencies [86af4d3]
- Updated dependencies [76307f2]
- Updated dependencies [76307f2]
- Updated dependencies [0876e6c]
- Updated dependencies [867f634]
  - @vatsonai/office-tools@0.3.0

## 0.2.0

### Minor Changes

- The server speaks MCP 2026-07-28: a client asks `server/discover` instead of the `initialize` handshake, and requests are stateless, with no `Mcp-Session-Id`. Clients of the 2025-era versions (2025-06-18, 2025-11-25 and older) still work, over stdio and HTTP, with sessions over HTTP as before. The tools, their schemas, the prompt, the resources and every flag are unchanged.

  The package is built on the v2 MCP SDK (`@modelcontextprotocol/server`) instead of `@modelcontextprotocol/sdk` 1.x. For library users:

  - `createOfficeServer()` returns the v2 `McpServer`. Pass it as a factory to `serveStdio` or `createMcpHandler` to serve both protocol eras.
  - `startStdioServer()` resolves to a handle with `close()`, not to the `McpServer`.
  - `connectOfficeServer()` connects one transport and speaks only the 2025-era protocol.
  - A tool name the server does not have is now a JSON-RPC error, not an error result.
  - Tools no longer list `execution: { taskSupport: "forbidden" }`; the v2 SDK has no tasks.
  - The stdio transport reads messages up to 64 MiB, the same as the HTTP body limit.

- A preview of each made file in the chat, for clients that show MCP Apps (Claude, ChatGPT, VS Code, Goose and others). When a client declares the `io.modelcontextprotocol/ui` extension, `create_workbook`, `create_deck`, `create_document` and the edit tools point to the view `ui://office/preview.html`, and their results add `structuredContent` (the file's name, path, size and URI, and an outline) and PNG images of the first 3 pages in `_meta` (at most 800 px wide and 300 KB together). The view shows the pages, the file name and size, and buttons to show more pages, export a PDF and save the file. Clients without MCP Apps get exactly what they got before.

### Patch Changes

- The package names its MCP Registry entry (`mcpName`), so the server can be listed in the official MCP Registry.
- Updated dependencies
  - @vatsonai/office-tools@0.2.0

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
  - @vatsonai/office-tools@0.1.0

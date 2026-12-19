# @vatsonai/office-tools

The framework-free core of the eleven Office tools: `create_workbook`,
`create_deck`, `create_document`, `write_csv`, `read_text`, `preview_file`,
`extract_style`, `export_pdf`, `edit_workbook`, `edit_document` and
`edit_deck`. Each tool is a function over a `ToolHost`: the host reads the
files the model names by path and saves the files the tools make. The
wrappers are hosts:

- [`@vatsonai/eve-office`](https://github.com/vatson-ai/vOffice/tree/main/packages/eve-office#readme) (eve extension)
- [`@vatsonai/office-mcp`](https://github.com/vatson-ai/vOffice/tree/main/packages/office-mcp#readme) (MCP server)
- [`@vatsonai/ai-sdk-office`](https://github.com/vatson-ai/vOffice/tree/main/packages/ai-sdk-office#readme) (AI SDK tools)

Part of [Vatson Office](https://github.com/vatson-ai/vOffice#readme).
Node 22 or newer. Most apps want one of the wrappers; use this package to
write another one.

## Example

```ts
import { createResultText, folderHost, runCreateDeck } from "@vatsonai/office-tools";

// Made files go to ./out; input files (templates, images, attachments) are read from ./in and ./out only.
const host = folderHost({ outDir: "out", allowDirs: ["in"] });
const result = await runCreateDeck({ filename: "Q3 review", spec: { title: "Q3 review", slides: [{ kind: "title", title: "Q3 review" }] } }, host);
console.log(createResultText(result)); // "Created Q3-review.pptx (... KB) at /.../out/Q3-review.pptx. ..."
```

A host of your own is an object with `read(path, maxBytes)` and
`save(filename, bytes, kind)`, plus `write(path, bytes)` when edits may
overwrite a file in place, and `runner` when LibreOffice runs next to the files.

## API

- Hosts: `ToolHost`, `folderHost({ outDir, allowDirs?, cwd? })`,
  `sandboxHost(sandbox, { outputDir? })`.
- Runners, each `(input, host, options?)`: `runCreateWorkbook`,
  `runCreateDeck`, `runCreateDocument` (options `locale`, `recalc`,
  `provenance`), `runWriteCsv`, `runReadFile`, `runPreviewFile`,
  `runExtractStyle`, `runExportPdf`, `runEditWorkbook`, `runEditDocument`,
  `runEditDeck`; and `runReadText(bytes, options)` for bytes without a path.
- Model text: `createResultText`, `readResultText`, `previewResultText`,
  `extractStyleResultText`, `exportPdfResultText`, `editResultText`.
- Input schemas (zod 4): `createWorkbookInput`, `createDeckInput`,
  `createDocumentInput`, `writeCsvInput`, `readTextInput`, `previewFileInput`,
  `extractStyleInput`, `exportPdfInput`, `editWorkbookInput`,
  `editDocumentInput`, `editDeckInput`; `TOOL_NAMES`; tool descriptions:
  `toolDescription(name, wording?)` (`GENERIC_WORDING` or `EVE_WORDING`).
- Guidance: `officeGuide(host)`, the text of the `office-files` skill for a
  host (`EVE_GUIDE_HOST`, `GENERIC_GUIDE_HOST`).
- Files on disk: `writeIntoDir` (writes through a temporary file, so a planted
  symlink is replaced, not followed), `resolveAllowedFile` (refuses paths
  whose real location is outside the allowed folders), `readFileCapped`,
  `decodeBase64`.
- Limits: `MAX_OUTPUT_BYTES` (25 MiB), `MAX_READ_BYTES` (50 MiB),
  `MAX_FINDINGS` (40).

## Licence

Apache-2.0.

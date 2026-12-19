# @vatsonai/office-render

Render, recalculate and validate Office files (`.docx`, `.xlsx`, `.pptx`)
with headless LibreOffice and Poppler. Bytes in; PNGs, a PDF, recalculated
bytes and findings out. Node 22 or newer.

Part of [Vatson Office](https://github.com/vatson-ai/vOffice#readme).

## Install

```bash
npm i @vatsonai/office-render
```

LibreOffice (`soffice`) and Poppler (`pdftoppm`) are found on the usual paths,
or set `OFFICE_SOFFICE_PATH` and `OFFICE_PDFTOPPM_PATH`. They are optional:
`validatePackage` and `scanWorkbook` need neither, and `findOfficeTools()`
returns `null` when one is missing, so callers can skip the rest.

```bash
# Debian or Ubuntu
sudo apt-get install -y --no-install-recommends libreoffice-calc libreoffice-impress libreoffice-writer poppler-utils fonts-crosextra-carlito
# macOS
brew install --cask libreoffice && brew install poppler
```

## Example

```ts
import { readFile, writeFile } from "node:fs/promises";
import { findOfficeTools, renderToPngs, validatePackage } from "@vatsonai/office-render";

const bytes = await readFile("review.pptx");
console.log((await validatePackage(bytes, "pptx")).issues);

const tools = findOfficeTools(); // null when LibreOffice or Poppler is missing
if (tools) {
  const { pages } = await renderToPngs(bytes, "pptx", { tools, dpi: 110 });
  await writeFile("slide-1.png", pages[0]);
}
```

## API

- **Render:** `renderToPngs(bytes, kind, opts?)`: PDF plus one PNG per page
  or slide.
- **Recalculate:** `recalcWorkbook(bytes, opts?)`: forced recalculation,
  the re-saved workbook and its formula errors.
- **Validate:** `validatePackage(bytes, kind?)`: zip, content types and parts.
- **Scan:** `scanWorkbook` (formula errors in cached values),
  `deckLayoutScan` / `scanDeckLayout` (text outside its box, off-centre
  bodies), `workbookLayoutScan` (cut text on printed pages),
  `flatLineCharts`, `detachedPieLegends`.
- **Tools:** `findOfficeTools`, `requireOfficeTools`,
  `OfficeToolsUnavailableError`.
- **Preview:** `previewFile(bytes, opts?)`: findings and a text outline of a
  finished file. Level 1 is pure JavaScript (the file's own shapes, cells and
  paragraphs, measured with `textWidth` / `wrappedLines`, the numbers the deck
  compiler fits text with). With `runner` (an eve sandbox handle, or
  `hostRunner()`) and LibreOffice there, level 2 renders and measures the
  real pages; with `images: true` it returns PNGs (at most 6, 1000 px wide,
  1.5 MB). Decks without LibreOffice get level 1.5 slide images, drawn as SVG
  and rasterised by resvg (WebAssembly, loaded on first use). The result says
  which level ran. `installOfficePreview(sandbox)` installs LibreOffice and
  Poppler in an apt-based sandbox.

Each call runs LibreOffice in a fresh profile in a temp folder and removes it
afterwards. No network.

## Licence

Apache-2.0. See [LICENSE](https://github.com/vatson-ai/vOffice/blob/main/LICENSE), [NOTICE](https://github.com/vatson-ai/vOffice/blob/main/NOTICE) and
[THIRD_PARTY_NOTICES](https://github.com/vatson-ai/vOffice/blob/main/THIRD_PARTY_NOTICES).

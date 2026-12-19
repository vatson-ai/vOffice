# @vatsonai/office-read

`.docx`, `.xlsx`, `.pptx` and `.csv` bytes to plain text for a model. No
runtime dependencies; Node 22 or newer.

Part of [Vatson Office](https://github.com/vatson-ai/vOffice#readme).

## Install

```bash
npm i @vatsonai/office-read
```

## Example

```ts
import { readFile } from "node:fs/promises";
import { readText } from "@vatsonai/office-read";

const result = await readText(await readFile("report.docx"), { maxChars: 50_000 });
// { kind: "docx", text, truncated, hidden, hiddenFlags }
```

## Behaviour

- **Kinds.** Detected from the bytes (zip contents, or a text check for CSV).
  `kind` is a hint only. Legacy binary files (`.doc`, `.xls`, `.ppt`), PDF and
  encrypted files throw `OfficeReadError` with code `unsupported`.
- **Text shape.** Workbooks: `[Sheet: name]`, one line per row, cells joined by
  ` | `, formulas as their cached value, numbers as their format shows them,
  dates as `YYYY-MM-DD`; with `cells: true` each value has its reference and
  each formula stands next to its result (`B6: =SUM(B2:B5) -> 1,200`), total
  rows marked. Decks: `[Slide n]`, one line per paragraph, table rows joined by
  ` | `, charts with their categories and series, then `Notes:`. Documents:
  paragraphs, headings with `#` marks, list items with `-` or the number Word
  shows, table rows joined by ` | `; tracked changes as `{+inserted+}` and
  `[-deleted-]` (`changes: "accepted"` reads them accepted), comments at their
  anchor with author, anchored text, state and replies. CSV: the decoded text.
- **Hidden content.** Hidden sheets, rows, columns and slides, Word text
  formatted as hidden, and comments are included and marked (`(hidden row)`,
  `[Slide 3 (hidden)]`, `[hidden text: ...]`, `[Comment #2 by ...: ...]`), so a model can
  treat them as data rather than as what the author meant to show.
  `includeHidden: false` leaves them out. `hiddenFlags` says which kinds exist
  either way; `hidden` is true when any does.
- **Limits.** `maxChars` (default 100 000) cuts the text and ends it with a
  `[truncated: ...]` line. Zip limits (`DEFAULT_ZIP_LIMITS`: file size, entry
  count, entry and total unpacked size) are checked before anything is
  unpacked, and each entry is inflated with an output cap, so a header that
  lies about its size cannot get past them. Workbooks stop after
  `XLSX_MAX_ROWS` rows.

## API

- `readText(bytes, opts?)`: `{ kind, text, truncated, hidden, hiddenFlags }`.
  Options: `kind` (a hint), `maxChars`, `includeHidden`, `changes`
  (`"marked"` or `"accepted"`), `cells`, `limits` (zip limits).
- `detectKind(bytes, limits?)`: `"docx" | "xlsx" | "pptx" | "csv"` or null.
- `OfficeReadError` with `code`: `unsupported`, `too_large` or `corrupt`.
- `DEFAULT_ZIP_LIMITS`, `DEFAULT_MAX_CHARS`, `XLSX_MAX_ROWS`.
- Number helpers used for cell text: `numberText`, `percentText`,
  `excelSerialText`, `formattedNumberText`.

## Licence

Apache-2.0. See [LICENSE](https://github.com/vatson-ai/vOffice/blob/main/LICENSE) and [NOTICE](https://github.com/vatson-ai/vOffice/blob/main/NOTICE).

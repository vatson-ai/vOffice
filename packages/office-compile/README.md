# @vatsonai/office-compile

Deterministic compilers from [`@vatsonai/office-spec`](https://github.com/vatson-ai/vOffice/tree/main/packages/office-spec#readme)
specs to Office files: `WorkbookSpec` to `.xlsx`, `DeckSpec` to `.pptx`,
`DocumentSpec` to `.docx`, rows to `.csv`. Each build step reports what it
could not do as findings a model can act on. Node 22 or newer.

Part of [Vatson Office](https://github.com/vatson-ai/vOffice#readme).

## Install

```bash
npm i @vatsonai/office-compile @vatsonai/office-spec
```

## Example

```ts
import { writeFile } from "node:fs/promises";
import { buildDeck, writeCsv } from "@vatsonai/office-compile";
import { EXAMPLE_DECK_SPEC } from "@vatsonai/office-spec";

const deck = await buildDeck(EXAMPLE_DECK_SPEC, { render: "never" });
if (deck.ok) await writeFile("review.pptx", deck.bytes);
else console.error(deck.feedback);

await writeFile("invoices.csv", writeCsv([["INV-1", 120.5], ["INV-2", "=HYPERLINK(...)"]], { header: ["Invoice", "Amount"] }));
```

The second CSV cell is written as `'=HYPERLINK(...)`, so a spreadsheet shows
it as text instead of running it.

## What the builders do

- **`buildWorkbook(spec, opts?)`**: parse and check, compile with live
  formulas, tables, named ranges, number formats and native charts, then fill
  the formula results. With LibreOffice installed it recalculates and reports
  formula errors (`stage: "formulas"`); without it IronCalc computes the
  results, and Excel recalculates on open either way. `recalc: "never"` skips
  both. Each sheet prints fit to one page wide, landscape when it is wider
  than portrait.
- **`buildDeck(spec, opts?)`**: parse and check, lay out every slide kind with
  a fit guard for text, native charts, a theme. Renders one PNG per slide when
  LibreOffice is installed (`render: "never"` skips it).
- **`buildDocument(spec, opts?)`**: headings with real heading styles,
  paragraphs, bullet and numbered lists with Word numbering, tables, page
  breaks, header and footer. A page number sits bottom right by default ("Page
  2 of 5" in the document language; `pageNumbers: "page"` or `"none"`), and a
  first heading that repeats the title is dropped.
  Business parts: tracked changes (`ins`/`del` runs, block `change`,
  `rowChanges`), comments with replies, a pre-filled table of contents,
  bookmarks, footnotes and endnotes, images (PNG, JPEG, SVG with PNG
  fallback) with numbered captions, sections with their own orientation,
  header and footer, a different first page, `clauses` lists (1, 1.1, 1.1.1)
  and `definitions`.
- **`markChanges(older, newer, { author, date? })`**: a redline `.docx` of two
  DocumentSpecs: word-level tracked changes, bold and italic kept, list items,
  definitions and table rows in and out. Accept all gives the new version,
  reject all the old one.
- **`writeCsv(rows, opts?)`** / **`csvText`**: RFC 4180, a byte order mark
  only when the text has non-ASCII characters (or `bom: true`), `,` `;` or tab, formula-injection guard, numbers and dates by
  locale when `locale` is set. A number cell has no trailing zeros (1200.50
  is written 1200.5); text is written as given, so pass `"1200.50"` as a
  string, or set `decimals` (a count per column, or `"column"` for each
  column's most decimals). The guard puts a `'` before text that starts with
  `=`, `+`, `-`, `@`, tab or carriage return, except text that is a plain
  decimal number such as `"-1200.50"`, which a spreadsheet reads as that
  number, and an international phone number such as `"+44 20 7946 0101"`
  (digits and separators only, so nothing can run; a spreadsheet that opens
  the CSV directly may compute it instead of showing the text).

**Templates.** `buildDocument`, `buildDeck` and `buildWorkbook` take
`template` (the bytes of a `.docx`/`.dotx`, `.pptx`/`.potx` or
`.xlsx`/`.xltx`). The output inherits from it:

- Word: theme, `styles.xml` (our headings, title, subtitle, captions and lists
  map to its styles by built-in name, so localised ids work), its list
  numbering (a numbered list restarts at 1), its table style, its last section
  (page size, margins, header and footer). Styles it lacks are added without
  fonts or colours, so they follow its defaults.
- PowerPoint: theme, slide masters, layouts and slide size. Each slide picks a
  layout by type, placeholders and name; titles, subtitles, bullets, slide
  numbers and footers go into the layout's placeholders; other shapes scale
  into its body area. The deck theme (fonts, accents for charts) comes from
  the master.
- Excel: theme, default font, header style, named cell styles, its first
  table style; chart series use the theme accents.

The template's own text, slides, sheets, data and document properties are
dropped. Notes on what was mapped or added are in `result.template.notes`.

Every builder returns `{ ok: true, bytes, spec, warnings, feedback, ... }` or
`{ ok: false, issues, feedback }`. `feedback` is plain text for the model.

## File metadata

By default a file names no program: no `Application` or `AppVersion` in
`docProps/app.xml` (also in the workbooks embedded behind deck charts), no
library name anywhere in the package, no AI mark, and `dc:creator` and
`cp:lastModifiedBy` empty. Title, language, and for decks `author` and
`company`, are written only when the spec gives them.

`provenance` (on `buildWorkbook`, `buildDeck`, `buildDocument` and the
`compile*` functions) is off by default. `true`, or `{ generator, date }`,
adds custom document properties in `docProps/custom.xml`, which Office shows
under File > Properties > Custom and nothing shows in the document body:

| Property | Type | Value |
|---|---|---|
| `AIGenerated` | boolean | `true` |
| `AIGenerator` | text | `generator`; left out when not given |
| `AIGeneratedAt` | date | `date`, default the build time (ISO 8601, UTC) |
| `DigitalSourceType` | text | `http://cv.iptc.org/newscodes/digitalsourcetype/trainedAlgorithmicMedia` (IPTC) |

```ts
await buildDocument(spec, { provenance: { generator: "Example Assistant 1.0" } });
```

Providers subject to the EU AI Act Art. 50(2) may need machine-readable
marking; this option writes it. Not legal advice.

## API

- Builders: `buildWorkbook`, `buildDeck`, `buildDocument`, `writeCsv`, `csvText`.
- Compilers without the checks around them: `compileWorkbook`, `compileDeck`,
  `compileDocument`.
- Metadata: `finishMetadata`, `provenanceProperties`, `DIGITAL_SOURCE_TYPE`.
- Formula results: `evaluateWorkbookSpec` (IronCalc), `writeCachedValues`,
  `copyCachedValues`, `fillChartCaches`.
- Review: `reviewWorkbookSpec`, `reviewDeckSpec`, `findingsFromIssues`,
  `formatFindings`, `lookAndFixWorkbook`, `lookAndFixDeck` (bring your own
  reviser and vision reviewer).
- Templates: `applyDocxTemplate`, `applyPptxTemplate`, `applyXlsxTemplate`,
  `deckThemeFromTemplate`, `pickLayout`, `workbookFontFromTemplate`.
- Redlines: `markChanges`, `redlineSpec` (the redline as a DocumentSpec),
  `diffInline`, `diffWords`, and `redlineRunsXml(oldText, newText, { author,
  date?, rPr?, firstId? })`, which returns `<w:r>`/`<w:del>`/`<w:ins>` XML to
  put in place of a paragraph's runs when editing an existing file.
- Layout helpers: `textWidth`, `fitText`, `wrappedLines`, `contrastRatio`,
  `lineAxisMin`, `barAxisMin`.

## Licence

Apache-2.0. See [LICENSE](https://github.com/vatson-ai/vOffice/blob/main/LICENSE), [NOTICE](https://github.com/vatson-ai/vOffice/blob/main/NOTICE) and
[THIRD_PARTY_NOTICES](https://github.com/vatson-ai/vOffice/blob/main/THIRD_PARTY_NOTICES).

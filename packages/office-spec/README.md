# @vatsonai/office-spec

The typed contract between a model and the Office compilers: zod schemas for
`WorkbookSpec` (.xlsx), `DeckSpec` (.pptx) and `DocumentSpec` (.docx), with
parse, normalise, spec checks, design rules and locale conventions. One
runtime dependency (zod 4); Node 22 or newer.

Part of [Vatson Office](https://github.com/vatson-ai/vOffice#readme).

## Install

```bash
npm i @vatsonai/office-spec
```

## Example

```ts
import { EXAMPLE_WORKBOOK_SPEC, formatIssues, parseWorkbookSpec } from "@vatsonai/office-spec";

const parsed = parseWorkbookSpec(EXAMPLE_WORKBOOK_SPEC);
if (parsed.ok) console.log(parsed.spec.sheets.map((s) => s.name), formatIssues(parsed.warnings));
else console.error(formatIssues(parsed.issues)); // one line per problem, with the spec path
```

`parse*Spec` validates the shape, normalises the spec (stable ids, formulas
without a leading `=`) and runs the semantic checks: references to sheets and
names that exist, English function names, text that fits a slide. Errors come
back as `issues`; problems that do not stop a file come back as `warnings`.

## API

- **Schemas and types:** `WorkbookSpecSchema`, `DeckSpecSchema`,
  `DocumentSpecSchema` and their parts (sheets, cells, tables, charts, slide
  kinds, document blocks). `WorkbookSpec` / `WorkbookSpecInput` and the same
  pair for decks and documents. Pass a schema to your model as the tool's
  input schema.
- **Parse and check:** `parseWorkbookSpec`, `parseDeckSpec`,
  `parseDocumentSpec` (each returns `{ ok, spec, warnings }` or
  `{ ok: false, issues }`), `normalize*Spec`, `check*Spec`, `formatIssues`.
- **Examples:** `EXAMPLE_WORKBOOK_SPEC`, `EXAMPLE_DECK_SPEC`,
  `EXAMPLE_DOCUMENT_SPEC`. Every slide kind and workbook feature appears once.
- **Design rules:** `DESIGN_RULES`, `rulesFor(format)`, `reviewChecklist`.
  The rules are written to the model; the
  [design rules page](https://github.com/vatson-ai/vOffice/blob/main/docs/design-rules.md)
  explains them.
- **Locales:** `DEFAULT_LOCALE` (`en-US`), `localeConventions(tag)`
  (language, date and money formats), `localeTag`, `CONVENTION_LOCALES`.
- **A1 references:** `parseCellRef`, `formatCellRef`, `parseRangeRef`,
  `parseQualifiedRange`, `quoteSheetName`, `columnToIndex`, `indexToColumn`.
- **Placeholders:** a value the brief did not give is marked `[[Amount]]` in
  any text, or `placeholder: true` on a workbook cell or a document run. The
  compilers show it as a marked `[Amount]` (workbook: pale orange fill, red text,
  a comment; deck and document: a highlighted run). `countPlaceholders(spec)`,
  `splitPlaceholders(text)`.
- **Text checks:** `checkStyle`, `proseStats`, `isHeadlineCase`.

## Licence

Apache-2.0. See [LICENSE](https://github.com/vatson-ai/vOffice/blob/main/LICENSE) and [NOTICE](https://github.com/vatson-ai/vOffice/blob/main/NOTICE).

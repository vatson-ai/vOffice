# @vatsonai/office-style

The style of a `.docx`, `.pptx` or `.xlsx` as data: a versioned
`StyleProfile` with the file's look and how its text is written, plain rules a
model can follow, and a check of new text against it. Deterministic, no
network; Node 22 or newer.

Part of [Vatson Office](https://github.com/vatson-ai/vOffice#readme).

## Install

```bash
npm i @vatsonai/office-style
```

## Example

```ts
import { readFile } from "node:fs/promises";
import { checkWritingStyle, describeStyle, extractStyle } from "@vatsonai/office-style";

const profile = extractStyle(await readFile("last-report.docx"));
const rules = describeStyle(profile); // at most 25 plain lines
// "Heading 1: Georgia, 18 pt, bold, #7A1F3D."
// "Tone: formal; the writer is \"we\", no \"I\", no contractions."
// "Bullets are short fragments of about 5 words, without end punctuation."

const findings = checkWritingStyle("# Our Plan For Next Year\nI think we'll grow.", profile);
// [{ rule: "Y2", path: "line 1", message: "Heading in title case; this style uses sentence case: ..." },
//  { rule: "Y6", path: "line 2", message: "Contraction in a style that writes none ..." }, ...]
```

To build a new file on the example's look, pass the same bytes as `template`
to `buildDocument`, `buildDeck` or `buildWorkbook` in
[`@vatsonai/office-compile`](https://github.com/vatson-ai/vOffice/tree/main/packages/office-compile#readme).

## What the profile holds

- **Theme**: name, the twelve theme colours, heading and body fonts.
- **Word**: page size, orientation and margins; the body style; title,
  subtitle, heading, caption and list styles (resolved through `basedOn` and
  defaults, matched by built-in name so localised style ids work); bullet and
  number formats; the table style and its header row; header and footer text
  with page fields as `{page}` and `{pages}`; whether headings are numbered.
- **PowerPoint**: slide size and aspect, background and text colour after the
  master's colour map, title and body text styles, every layout with its type
  and placeholder boxes (inches), chart colours.
- **Excel**: default font, the header row look, number formats, column widths,
  named cell styles, table styles, chart colours.
- **Writing**: language (declared and detected), word and sentence counts,
  sentence length (mean, median, 90th percentile), heading case, numbering
  and end punctuation, bullet form, end punctuation and length, date and
  number formats seen; for English text also passive share, register (we, you,
  I, contractions, formal markers, tone) and frequent terms.

`StyleProfileSchema` (zod) validates it; `STYLE_PROFILE_VERSION` is 1.

## Heuristics

All rules are simple and fixed, so the same file always gives the same
profile. They are written out at the top of `src/writing.ts`,
`src/language.ts` and `src/check.ts`. In short:

- Language: stopword hits for ten European languages; a language needs 30+
  words, an 8% hit rate and a 1.5x lead over the next.
- English heuristics (passive voice, register, terms) run only when the text
  is English and has 80+ words. Other languages get the language and the
  generic metrics only.
- Names (capitalised words not at a sentence start), numbers and e-mail
  addresses never become terms.
- `checkWritingStyle` rules `Y1` to `Y8`: sentence length, heading case,
  heading numbering, bullet form, bullet end punctuation, register, passive
  voice, words to avoid. A rule runs only when the profile has enough evidence
  for it. Every finding is a warning.

## Not in scope

Learning a style over many documents, choosing a template by document type or
recipient, style memory per company or person, writing rules for languages
other than English, and brand kits.

## Licence

Apache-2.0. See [LICENSE](https://github.com/vatson-ai/vOffice/blob/main/LICENSE) and [NOTICE](https://github.com/vatson-ai/vOffice/blob/main/NOTICE).

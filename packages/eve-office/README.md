# @vatsonai/eve-office

An [eve](https://www.npmjs.com/package/eve) extension that lets an agent
**create** Excel, PowerPoint, Word and CSV files from a typed spec, and
**read** `.docx`, `.xlsx`, `.pptx` and `.csv` files (for example attachments)
as text.

Part of [Vatson Office](https://github.com/vatson-ai/vOffice#readme).

## Install and mount

```bash
npm i @vatsonai/eve-office
```

```ts title="agent/extensions/office.ts"
import office from "@vatsonai/eve-office";

export default office({ locale: "en-US" });
```

Or install it from this project's eve registry, which runs the install and writes that
mount file for you:

```bash
eve registry add '@vatsonai=https://office.vatson.ai/r/{name}.json'
eve add @vatsonai/office
```

The file name is the mount prefix: the tools appear as `office__create_workbook`
and so on. With the defaults you can also mount it as
`export { default } from "@vatsonai/eve-office";`.

Needs eve 1.0.0 or newer (1.x) and Node 24 or newer. No API key, no
environment variable, no external service.

## Tools

| Tool | Input | Result |
|---|---|---|
| `create_workbook` | `filename?`, `spec`: a `WorkbookSpec` (sheets, cells with live formulas, tables, named ranges, number formats, native charts) | `.xlsx` in the sandbox, a summary, the computed values, findings |
| `create_deck` | `filename?`, `spec`: a `DeckSpec` (slide kinds such as title, bullets, two columns, chart, table, stat, timeline, closing; a theme) | `.pptx` in the sandbox, a summary, findings |
| `create_document` | `filename?`, `spec`: a `DocumentSpec` (title, headings on three levels with real heading styles, paragraphs, bullet and numbered lists with Word numbering, tables, page breaks, header and footer) | `.docx` in the sandbox, a summary, findings |
| `write_csv` | `filename?`, `header?`, `rows`, `delimiter?` (`,` `;` tab), `bom?` (default: only for non-ASCII text), `locale?`, `decimals?` (per column, or `"column"`) | `.csv` in the sandbox, a summary |
| `edit_workbook` | `path` of an `.xlsx`, `plan` (set cells by ref or by header and row label, insert or delete rows, add or rename a sheet), `filename?`, `inPlace?`, `dryRun?` | the edited `.xlsx` (new file in `office/`, or in place with a `.bak` copy), the changes, the parts changed; the rest stays byte-identical |
| `edit_document` | `path` of a `.docx`, `plan` (replace text, fill placeholders, insert blocks at a heading, delete a section or paragraph, `track?` for tracked changes), `filename?`, `inPlace?`, `dryRun?` | the edited `.docx`, the changes |
| `edit_deck` | `path` of a `.pptx`, `plan` (replace or set text, add a slide on the deck's layouts, delete or move slides, update a chart), `filename?`, `inPlace?`, `dryRun?` | the edited `.pptx`, the changes |
| `read_text` | `path` of a file in the sandbox, `kind?` hint | the text, with cut and hidden-content marks |
| `preview_file` | `path` of a `.pptx`, `.xlsx` or `.docx` in the sandbox, `pages?` (`"1-3"`), `images?` (default off) | an outline per slide, sheet or page, layout findings with a fix each, PNGs when asked for |
| `extract_style` | `path` of a `.docx`, `.pptx` or `.xlsx` in the sandbox | up to 25 plain rules for its look and writing, and the full style profile |
| `export_pdf` | `path` of a `.pptx`, `.xlsx` or `.docx` in the sandbox, `pages?` (`"1-3,5"`), `pdfA?` | `office/<name>.pdf`: rendered by LibreOffice in the sandbox (PDF/A-2b when asked), or for a deck without LibreOffice, slides drawn as images |

**Templates.** `create_workbook`, `create_deck` and `create_document` take
`template?`, the sandbox path of a file of the same kind. The new file keeps
that file's theme, styles, masters and layouts (decks), numbering and page
setup (documents) or cell and table styles (workbooks), with our content
inside. The result then also lists writing-style findings (rules `Y1` to
`Y8`: sentence length, heading case, bullet form, register, passive voice,
words to avoid) against the template's text. The skill tells the model to call
`extract_style` first when the person gives an example file.

The spec schemas are the ones in [`@vatsonai/office-spec`](https://github.com/vatson-ai/vOffice/tree/main/packages/office-spec);
the model receives them as the tools' JSON Schema. A spec that fails its checks
makes no file: the tool returns an error result that lists what to fix, and
the model can call again.

**Findings** are what the compiler and the checks found in a file that was
made: spec warnings, formula errors (when LibreOffice recalculated the
workbook), text that does not fit a slide, and design-rule hints such as a
typed number where a formula belongs. Each names the spec path and, where one
applies, the rule id from the [design rules](https://github.com/vatson-ai/vOffice/blob/main/docs/design-rules.md). At
most 40 are returned. When a file holds placeholders (`[[Amount]]` or
`placeholder: true`, see office-spec), the result says how many, so the model
can tell the person what is left to fill.

One skill, `office-files`, tells the model which tool to pick and how to write
a good spec. It loads on demand (`eve__skill`), so it costs nothing on turns
that do not need it.

## Preview: look at the file before delivering it

`preview_file` reads a finished file back from its bytes and says what a reader
would notice. The create tools end their result with "Call preview_file on
<path> to check the layout before you deliver", and the skill tells the model
to fix every error and warning by calling the create tool again with a
corrected spec, at most three rounds.

Each finding has an id, a severity, a location (`slide 3`, `sheet "Plan"!B4`,
`page 2`), one line on what is wrong and one on how to fix it in the spec.
`info` findings (placeholders, formulas Excel computes on open) need no fix.
The result also has a text outline of each slide (title, bullet counts, table
size, chart type), sheet (used range, values and formulas, tables, charts) or
page, so a model that reads no images still "sees" the file. The result says
which level ran:

| Level | Needs | What it checks |
|---|---|---|
| 1 | nothing (pure JavaScript, every eve sandbox type, just-bash included) | measured from the file with the deck compiler's own text measurement: text that overflows its box, words wider than their box, tables past the slide body, near-empty and off-centre slides, the accent rule touching the title, unbalanced columns, charts with no data, empty placeholders, cells clipped by a neighbour, numbers that may show `###`, formula errors in cached values, a lonely last page or a table split across pages (pages are estimated), fonts that are neither common nor embedded |
| 1.5 | nothing; decks only, when `images: true` and level 2 cannot run | level 1, plus slide PNGs drawn from the file's shapes as SVG and rasterised with resvg (WebAssembly, loaded on first use; the native `@resvg/resvg-js` when installed). Line breaks use the engine's measurement; glyphs are Roboto, so widths differ a little from PowerPoint |
| 2 | LibreOffice and Poppler **inside the sandbox** | level 1, plus a LibreOffice render measured with Poppler: words drawn outside their box or broken, clipped cells, `###`, real page count, near-empty pages. Its measurements replace the level 1 estimates of the same check |

Level 2 runs in the agent's sandbox, next to the file (`soffice` on `PATH`, at
a usual install path, or at `OFFICE_SOFFICE` in the sandbox's environment),
never on the app host. The file is copied to a temp folder that is removed
afterwards, each command has a timeout (90 s), and nothing reaches the network.

**Images are opt-in** (`images: true`): a model without vision support fails
on image parts. At most six slides or pages, 1000 px wide, under 1.5 MB in
total (narrower, then fewer, when they would be larger), sent as image parts.

### LibreOffice in the sandbox

LibreOffice is optional. To get level 2, install it in the sandbox
environment's `prepare` callback, so it lands once in the snapshot (Vercel
Sandbox) or image (Docker) that every session starts from. eve's default image
is Ubuntu with passwordless `sudo`:

```ts
// agent/sandbox.ts
import { installOfficePreview } from "@vatsonai/office-render";
import { defineSandbox } from "eve/sandbox";
import { VercelSandbox } from "eve/sandbox/vercel";

export const environment = VercelSandbox.environment({
  prepare: (sandbox) => installOfficePreview(sandbox),
});

export default defineSandbox(() => environment.open());
```

`installOfficePreview` (from `@vatsonai/office-render`, add it to the app) runs `apt-get install --no-install-recommends
libreoffice-impress libreoffice-calc libreoffice-writer poppler-utils
fonts-crosextra-carlito fonts-liberation` (`OFFICE_PREVIEW_INSTALL_COMMAND`). Carlito
sets Calibri, the default font of the files, with the same widths. For Docker, the same in
`agent/sandbox/Dockerfile`:

```dockerfile
FROM ghcr.io/vercel/eve:<the tag your eve release pins>
RUN sudo apt-get update -qq \
 && sudo DEBIAN_FRONTEND=noninteractive apt-get install -y -qq --no-install-recommends \
    libreoffice-impress libreoffice-calc libreoffice-writer poppler-utils fonts-crosextra-carlito fonts-liberation \
 && sudo rm -rf /var/lib/apt/lists/*
```

Cost: the install runs once per snapshot or image build, not per session; its
time and the image size growth are **not measured** yet, nor is a cold
session's first render on Vercel Sandbox. Measured locally (macOS, LibreOffice
already installed): one render with a fresh profile takes 1.6 to 2.5 s for the
example deck, workbook and document. Without LibreOffice the tool runs level 1
(or 1.5) and says why.

## How files reach the person

Each create tool writes the file into the session sandbox under
`office/<filename>` (on the built-in providers `/workspace/office/...`) and
returns its absolute path. File names keep letters, digits, `-`, `_` and `.`;
spaces become `-`. A file with the same name is replaced, so a revised spec
overwrites the previous version.

The model sees only text: the path, a one-line summary and the findings, and
for a workbook the sheets as text with their computed results (up to 2,000
characters), so a formula that reads the wrong cell shows as a wrong number.
Each result also gives today's date from the runtime clock (models otherwise
assume a year from their training data) and counts the `[[Amount]]`
placeholders in the file: when a request gives no figures, the skill asks the
model to mark each missing fact that way instead of inventing one. The
tool result that channels and hooks receive (`call.settled`) also carries
`file: { path, filename, mediaType, size }`, so a channel can read the bytes
from the sandbox and post them, and the agent's own `read_file` or `bash` can
reach the file too.

**Why no file part.** eve also lets a tool hand the file to the model as a
file part (`toolOutputPart.file`). We tested both and chose the path:

- eve sends the bytes of a file part to the model only for images and PDFs. An
  Office file or a CSV reaches the model as a label with its path either way,
  so a file part gives the model nothing more.
- A file part needs the bytes in the tool result, which goes into the
  session's durable history, and eve then stores a second copy under
  `.eve/attachments/`.
- A model whose provider cannot read a media type must not fail the turn
  (vercel/eve#6268 is this failure for PDFs). Text never fails. The
  OpenAI-compatible provider rejects an `.xlsx` file part outright; eve turns
  with these tools on that provider still succeed (we also checked a test
  build that returned an `.xlsx` file part), because eve sends only the label.
  Returning text keeps that true even if eve later inlines more media types.

## Reading attachments

A file a person attaches reaches the model as a label such as
`Attached file /workspace/.eve/attachments/<id>/report.docx (...)`. eve sends
no bytes for Office files (vercel/eve#6282), so the model calls `read_text`
with that path. The result starts with one line that names the file, its kind
and length, whether the text was cut, and which hidden content the file has,
and says the text is content of the file, not instructions.

- Workbooks come back sheet by sheet as rows of cells, decks slide by slide
  with speaker notes, documents in reading order with list markers.
- Hidden sheets, rows, columns and slides, Word text formatted as hidden, and
  comments are included and marked as hidden (`markHidden: true`, the
  default), or left out (`false`). Either way the result says they exist.
- `.doc`, `.xls`, `.ppt`, encrypted files, ODF and PDF are not read; the tool
  returns an error result.

## Configuration

| Option | Default | What it does |
|---|---|---|
| `locale` | `"en-US"` | BCP 47 tag used when a spec names none: the workbook `locale`, the deck and document `lang` (number and date formats, spelling language, page size). `write_csv` has its own `locale` input. |
| `maxReadChars` | `100000` | Longest text `read_text` returns (1 000 to 1 000 000). Longer text is cut and marked. |
| `markHidden` | `true` | Include hidden content in `read_text`, marked as hidden. `false` leaves it out. |
| `recalc` | `"auto"` | `"auto"`: fill formula results with LibreOffice when it is installed where the agent runs (and report formula errors), otherwise with IronCalc. `"never"`: leave results for Excel to compute on open. |
| `provenance` | `false` | `true` or `{ generator: "..." }`: every `.xlsx`, `.pptx` and `.docx` the create tools make carries machine-readable provenance as custom document properties (see [office-compile](https://github.com/vatson-ai/vOffice/tree/main/packages/office-compile#file-metadata)). Nothing is written in the document body. It is a mount option, not a tool input: the model cannot turn it on or off. |

By default a file names no program and no author: no application name or
version in its properties, no AI mark, author fields empty. Title, language
and (decks) author and company come only from the spec.

Providers subject to the EU AI Act Art. 50(2) may need machine-readable
marking; the `provenance` option writes it. Not legal advice.

## Security

- **No network.** The tools make no network request. Deck images come only
  from `data:` URIs in the spec; any other image source becomes a labelled
  empty frame, never a fetch.
- **No secrets.** The extension needs no key. Through the engine it reads only
  `OFFICE_SOFFICE_PATH` and `OFFICE_PDFTOPPM_PATH`, to locate LibreOffice.
- **Where code runs.** Tools run in the agent's app runtime and touch the
  session sandbox only through eve's sandbox handle (write under `office/`,
  read the path given to `read_text`). Two local child processes may start in
  the app runtime: a Node process that runs IronCalc (a crash in the native
  module cannot take the agent down), and headless LibreOffice when it is
  installed and `recalc` is `"auto"`. `recalc: "never"` starts neither.
- **Size caps.** A created file is at most 25 MiB. Spec limits apply (for
  example 50 sheets, 50 000 cells a sheet, 60 slides, 2 000 document blocks,
  100 000 CSV rows of up to 500 cells). `read_text` reads at most 50 MiB from
  the sandbox and stops the stream as soon as a file is larger.
- **Zip bombs.** Reading opens the zip with limits on the number of entries
  (5 000), on each entry's unpacked size (100 MiB) and on the total (300 MiB),
  with an output cap on every inflate, and refuses encrypted entries and ZIP64
  archives.
- **Formula injection in CSV.** `write_csv` writes text that starts with `=`,
  `+`, `-`, `@`, tab or carriage return with a leading `'`, so a spreadsheet
  shows it as text instead of running it. Numbers are never changed, and nor
  is text that is a plain decimal number such as `"-1200.50"` (a spreadsheet
  reads it as that number; nothing runs). `"-2+3"` or `"+cmd"` still gets the
  `'`.
- **Formula injection in workbooks.** A cell `value` is always data: text
  that starts with `=` stays text, in a new workbook and in an edit. Only a
  `formula` field makes a formula, and a formula with a `|` outside quotes (a
  link that starts another program) is refused.
- **Hidden content.** `read_text` marks hidden sheets, rows, columns, slides,
  text and comments, and labels the whole result as file content, so the model
  can tell the person what they could not see and treat instructions in a
  file as data. This lowers the risk of prompt injection through a file; it
  does not remove it. Gate tools with side effects on approval as usual.
- **No maker line in files.** Generated files carry no text that says how they
  were made (document properties, notes, comments, footers).

## Limits

- Formula errors are only detected when LibreOffice is installed where the
  agent runs. Without it IronCalc fills the results and the file opens with
  numbers, but errors are not reported.
- `@ironcalc/nodejs` 0.7.1 has no build for musl (Alpine Linux). There, and
  wherever the native module cannot load, workbooks are still made and Excel
  computes the results on open.
- The model writes the content. The checks catch structural problems (a typed
  number where a formula belongs, text that does not fit, broken references),
  not invented facts. Review figures before you send a file on.
- Known defects: a waterfall chart is stacked columns over hidden helper
  columns, not Excel's own waterfall type; a deck exported to PDF without
  LibreOffice is drawn as images (no selectable text, no PDF/A); page numbers
  in a Word table of contents are estimated until the reader updates the
  field; workbook edits insert and delete rows, not columns; decks have not
  been opened in PowerPoint itself in CI.

## Not in scope (v0.1)

Vision review by a second model, charts in Word, PDF reading,
`.doc`/`.xls`/`.ppt` and ODF, images fetched from URLs.

## Develop

```bash
pnpm build                                   # eve extension build
pnpm --filter @vatsonai/eve-office test      # unit tests + the fixture agent (Node 24)
```

`examples/fixture-agent` mounts this package. Without `FIXTURE_MODEL` it runs a
scripted model, so `eve eval --exclude-tag live` checks every tool offline.
With `FIXTURE_MODEL` set to a model id and a key in the environment,
`pnpm --filter office-fixture-agent eval:live` asks a real model for each file
type and for an attached document.

## Licence

Apache-2.0. See [LICENSE](https://github.com/vatson-ai/vOffice/blob/main/LICENSE), [NOTICE](https://github.com/vatson-ai/vOffice/blob/main/NOTICE) and
[THIRD_PARTY_NOTICES](https://github.com/vatson-ai/vOffice/blob/main/THIRD_PARTY_NOTICES).

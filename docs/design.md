# Default design system

The compilers give every workbook, deck and document one look, so a deck and
the workbook behind it read as one set. The values live in
`packages/office-spec/src/design.ts` (`PALETTE`, `TYPE_SCALE`,
`SPACING_SCALE`); the compilers read them from there. A spec can still set
its own deck theme, workbook font or cell styles; these are the defaults.

The choices come from our blind A/B reviews of the files on the same
briefs: what reviewers marked down (pale headers, money without a currency,
tables without totals, thin slides, highlighted placeholders, a policy that
spills onto a second page) and what they rated well.

## Palette

| Token | Hex | Used for |
|---|---|---|
| `ink` | `1F2937` | Body text |
| `accent` | `1F3A5F` | Headings, header bands, title rules, chart series 1, card markers |
| `accent2` | `C2410C` | Highlights, chart series 2 |
| `muted` | `6B7280` | Captions, notes, footers, field labels |
| `rule` | `D1D5DB` | Table grid, hairlines |
| `surface` | `EEF2F7` | Totals rows in documents (cards use the accent at about 8%) |
| `onAccent` | `FFFFFF` | Text on the accent |
| `placeholder` | `A4161A` | `[[...]]` on light backgrounds, bold, no fill (7.8:1 on white) |
| `placeholderOnDark` | `FFB4A9` | `[[...]]` on dark backgrounds: cover slides, header bands (6.8:1 on the accent) |
| `positive` / `negative` / `caution` | `15803D` / `B91C1C` / `B45309` | + / - / ! markers, status words (on track, late, at risk) |
| `inputText` / `inputFill` | `0000FF` / `FFF2CC` | Workbook input cells (the finance convention) |

Rules:

- One accent per file. The dark blue prints well in black and white and reads
  as business; a spec may pick another accent for a brand.
- Placeholders are text, never a box: bold dark red on light backgrounds,
  light coral on dark ones. A workbook input that is a placeholder keeps its
  pale yellow input fill.
- Headers are a dark band with white bold text, in workbooks (loose header
  rows and tables), deck tables and document tables. A pale header fill is
  replaced by the band.

## Type scale

| Format | Role | Size (pt) |
|---|---|---|
| Deck (13.33 x 7.5 in) | Cover title / section title | 40 / 36 |
| | Slide title (steps down to 28, 24, 22 to fit two lines) | 32 |
| | Body text (steps down to fit) | 22 to 16 |
| | Card title / card text | 20 to 14 / 16 to 12 |
| | Captions, axis labels | 14 |
| | Footer, slide number | 10 |
| Document | Title | 24 |
| | Heading 1 / 2 / 3 | 15 / 12.5 / 11 |
| | Body | 11 |
| | Table text | 10 |
| | Caption, footer | 9 |
| Workbook | Sheet title | 15 |
| | Cells | 11 (the workbook font) |
| | Notes under tables | 10, italic, grey |

One font family per file. Hierarchy comes from size, weight and the accent
colour, not from more fonts.

## Font

The default is Calibri (`FONT_FAMILY`). We chose it for three reasons:

- It ships with Microsoft Office on Windows and Mac, so every reader has it.
- LibreOffice sets it in Carlito, which has the same advance widths. On
  Debian and Ubuntu, install `fonts-crosextra-carlito`. The LibreOffice build
  for macOS bundles Carlito. A line breaks in the same place in Word,
  PowerPoint, Excel and our renders, so the fit checks measure what the
  reader sees.
- It is a humanist sans that reads better at 10 and 11 pt than Arial, and it
  is about 10% narrower, so tables and cards hold more text.

Aptos, the newer Office default, has no metric-compatible free twin, so a
Linux render would set it in another font with other widths. The fit
measurement (`text-measure.ts`) keeps Arial-class widths. That is
conservative for Calibri: text that fits the measure fits the page. Word's
line height for Calibri is 1.22 em, and the page preview uses that value.

## Spacing scale

- Documents (twips, 1/20 pt): 6 pt after a paragraph, single line spacing
  (Calibri's own line is already open), 3 pt after a list item, 13 pt before
  and 4 pt after a level-1 heading, table cells padded 3.5 pt top and bottom
  and 5.5 pt left and right. Tables are ruled between rows only: no vertical
  lines and no side frame. List text sits 3/8 in from the margin, and a
  nested item sits under its parent's text. The title
  block (title, one metadata line) closes with an accent rule. A short policy
  fits its page; the preview reports a spill.
- Decks (inches): 0.6 in side margins, the title band at 0.38 in, the body
  from 1.55 in to 6.75 in, 0.25 in between cards and inside them. A group
  (cards, stats, a short table, a timeline) is centred in the body by its
  measured height.

## Structure defaults

- Totals: deck and document tables take `total` (the compiler sums figure
  columns and writes `[[Total <column>]]` under placeholder columns). A
  workbook table's totals row sums its money columns unless told otherwise.
- Currency: a header or label that names a currency ("Budget (EUR)", "Opening
  cash (USD)", a header row whose corner cell says "EUR") puts it in every
  amount cell below or beside it, in the file's locale ("€1,200" in English,
  "1.200 €" in German, "1 200 Ft" in Hungarian). Counts, shares and rates stay
  bare.
- Notes: a workbook sheet's `notes` go one free row under its tables, small,
  italic and grey; a deck table's `note` is one line under the table.
- Structured slides: `cards` (risks with Impact, Likelihood, Mitigation; next
  steps with Owner, Due, Status; a summary list) and `decision` (the ask, then
  one labelled line per fact). Short card sets sit side by side, longer ones
  as bands.
- Charts: no tick marks, no border, no rounded corners, a hairline grid
  (`E5E7EB`), a light baseline under the categories and no line on the value
  axis. The title is regular weight in the ink colour, 13 pt at most in
  workbooks. Axis labels and the legend are 9 pt and grey. Series take the
  accent, then the second accent.
- Value labels: on by default when there are few points. In workbooks that
  means a plain column, bar or line chart on one axis with at most 8 points,
  when the number format is known (the cells' money or number format). In
  decks it means columns or bars with at most 3 series and 12 points, or one
  line with at most 8 points. `showValues` overrides the rule. Workbook
  pies and doughnuts with at most 8 slices show percent shares on white boxes.
  A doughnut hides shares under 3%, because they do not fit on the ring. A chart with a
  value on every point drops the value axis and its grid. In a deck the unit
  moves into a caption above the chart. Every label flag is written,
  because LibreOffice reads a missing flag as on.
- Workbook sheets read as reports. A sheet with a table or a header row hides
  the cell grid (`gridlines: true` keeps it). A table that starts in the
  first 10 rows and runs more than 20 rows below its header freezes at the
  header. Sheets print centred across the page (`print.centre: false`
  turns that off). Input cells keep blue text on pale yellow.
- Deck tables are ruled between rows only, like document tables. Big figures
  on stat cards are centred in their frame.

## Checks

`preview_file` level 1 reports what reviewers penalise, each with the spec
change that fixes it: `table-no-total`, `money-no-currency`, `pale-header`,
`sparse-slide` (content under a quarter of the body height),
`single-element`, `monotone-deck` (three bullet or table slides in a row) and
`page-spill` (a short document running a little onto a second page).

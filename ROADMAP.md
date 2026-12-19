# Roadmap

Where Vatson Office is going, in order. Each item has an issue in the
[0.4 milestone](https://github.com/vatson-ai/vOffice/milestones); comment
there if you want to help or think the order is wrong.

The goal: files made and edited with these packages are better than the ones a
model gets by writing code for each file, and we can show it with numbers.

## 1. A public benchmark

A fixed set of real tasks (create and edit, for Excel, Word and PowerPoint,
starting from files saved by Office and LibreOffice), scored by automatic
checks (live formulas, correct totals, nothing overflows, untouched parts
unchanged, the file opens clean) and by a rubric for how the pages look. Every
release publishes its score next to a baseline where the model writes code in
a sandbox. Engine changes that lower the score do not ship.

## 2. Editing any file people send

- Find what to change by clause number, heading, table header, named range or
  slide title, with the closest matches when nothing fits.
- New edits: move or copy a clause or section, renumber, table columns,
  merge and split cells, apply a style, accept or reject tracked changes,
  reply to and resolve comments, replace an image, swap a chart type, restyle
  a deck to a template.
- A round-trip suite of real-world files: an edit never changes a part it does
  not target.
- Tracked changes by default for edits to a person's Word file.

## 3. Better files from a spec

- **Excel:** model patterns (inputs, calculations, outputs; scenarios;
  sensitivity tables; roll-ups; a checks row), pivot-style summaries, combo and
  stacked charts, sparklines, a stricter formula linter.
- **PowerPoint:** a layout grid that combines text, chart, image and number
  blocks and splits a slide that does not fit; process, matrix, team and
  pricing slides; an open icon set.
- **Word:** cross-references that stay right when clauses move, captions,
  tables that repeat their header and do not split rows, watermarks.
- **PDF:** fill forms, merge, stamp, read PDFs as text.

## 4. Findings that fix themselves

Layout findings come with a proposed patch (shorten, split, widen, reflow)
the model can accept, and a short render, critique and fix loop in the
playbooks.

## 5. Brand and templates

Take the look of any file a person gives (fonts, colours, spacing, logo,
layouts) and use it across all three formats; six default themes that match
across Excel, PowerPoint and Word.

## 6. Reach

- A container image of the MCP server with LibreOffice and fonts.
- A Python package over the same engine.
- Examples for calling the HTTP server from other languages.
- The eve registry hosted, and listings in MCP registries.

## Not planned

- A rewrite in another language. The MCP server already works from any
  language.
- A hosted service. Everything runs in your own backend.

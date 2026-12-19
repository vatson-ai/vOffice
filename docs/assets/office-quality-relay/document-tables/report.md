# Editable Word table comparison

Both versions use the same inputs and workspace version 0.3.1. The before files use relay commit `1a71f7a`. The expense policy comes from the [frozen comparison source](../source.json). The workshop register is a synthetic fixture with 34 checks, a totals row, a caption, two adjacent borderless tables, and a numbered list.

| Fixture | Before | After |
|---|---|---|
| Expense policy | [DOCX](expense-policy-before.docx) · [1](expense-policy-before-page-1.png) | [DOCX](expense-policy-after.docx) · [1](expense-policy-after-page-1.png) |
| Workshop register | [DOCX](inspection-register-before.docx) · [1](inspection-register-before-page-1.png) · [2](inspection-register-before-page-2.png) · [3](inspection-register-before-page-3.png) | [DOCX](inspection-register-after.docx) · [1](inspection-register-after-page-1.png) · [2](inspection-register-after-page-2.png) · [3](inspection-register-after-page-3.png) |

The candidate uses 11 pt data cells, up to 7 pt of horizontal padding per side, 2.5 pt of vertical padding, and vertically centered values in rows that fit on a page. The inspection notes column gains 27 pt. The total label wraps onto two lines and the value remains right aligned. Both registers fill three pages with the header repeated on each page. All records stay whole and the caption follows the total. The two adjacent borderless tables remain distinct editable tables. The numbered handover steps stay with their heading.

Both expense policies fit on one page. The space from the last table rule to the first visible part of “How to claim” shrinks from about 28 pt to 16 pt in the 150 DPI renders. An early candidate gave data cells 4 pt of vertical padding and split the longer expense-policy benchmark across three pages. The final spacing passes the existing two-page benchmark, including its heading and table placement check.

All eight page images were inspected. Native cell and paragraph text, list markup, numbering definitions, and rendered word counts agree within each pair. The register contains each asset ID once and its 34 inputs sum to 969 minutes. The policy's nine items retain their two list levels. ECMA-376 and semantic validation passed for all four DOCX files across 80 XML parts. An oversized-row regression checks the native split property. Desktop Word pagination and edit/save behavior remain unverified.

## Reproduce the candidate

Build the workspace compiler with Node 24 and run the [fixture builder](../../../../scripts/office-quality-relay/build-document-tables.mjs). The render pass used the managed documents skill and bundled LibreOfficeDev at 150 DPI.

```sh
pnpm --filter @vatsonai/office-compile build
work=$(mktemp -d)
runtime="$HOME/.cache/codex-runtimes/codex-primary-runtime/dependencies"
word_skill="$HOME/.codex/plugins/cache/openai-primary-runtime/documents/26.905.11957/skills/documents"
node scripts/office-quality-relay/build-document-tables.mjs "$work"
for file in "$work"/*.docx; do
  "$runtime/python/bin/python3.12" "$word_skill/render_docx.py" "$file" \
    --output_dir "${file%.docx}" --dpi 150 --emit_pdf
done
pnpm validate:ooxml "$work"
```

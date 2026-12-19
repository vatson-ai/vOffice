# Word document design controls

The expense policy uses the [frozen comparison source](../source.json). The workshop maintenance procedure is a hand-written pagination fixture. Each pair uses identical text and native Word blocks. Both versions use workspace 0.3.1.

| Fixture | Default editable file and pages | Designed editable file and pages |
|---|---|---|
| Expense policy | [DOCX](expense-policy-default.docx) · [1](expense-policy-default-page-1.png) | [DOCX](expense-policy-designed.docx) · [1](expense-policy-designed-page-1.png) |
| Maintenance report | [DOCX](maintenance-report-default.docx) · [1](maintenance-report-default-page-1.png) · [2](maintenance-report-default-page-2.png) · [3](maintenance-report-default-page-3.png) | [DOCX](maintenance-report-designed.docx) · [1](maintenance-report-designed-page-1.png) · [2](maintenance-report-designed-page-2.png) · [3](maintenance-report-designed-page-3.png) |

Both policy versions fit on one page. The designed policy uses 11.5 pt body text, a 27 pt title, and 60 pt side margins. Its full spending-limit introduction fits on one line after widening the text area. The table and both list levels remain readable. The large gap between the end of the table and “How to claim” is visible in both versions.

Both reports have a cover and two body pages. The designed report uses a centered 33 pt cover title, 12 pt body text and 1.14× line spacing. Page 2 ends after “Planning” and page 3 starts at “Work record.” In the default report, “Verification” spans pages 2 and 3. The last body page has more text in the designed version, with all headings attached to the paragraphs they introduce.

All eight 150 DPI images were inspected. Native XML and normalized PDF text agree within each pair. The policy files pass the frozen source check for text, table contents, heading styles, and nine items across two native list levels. Five XML parts in the default policy, including styles and document body, are byte-identical to the repository sample. The four files passed ECMA-376 and semantic validation across 92 parts, with zero errors and warnings. Microsoft Word desktop editing remains unverified.

## Reproduce

Build the workspace with Node 24 and run the [fixture builder](../../../../scripts/office-quality-relay/build-document-design.mjs). The render pass used the managed documents skill, bundled LibreOfficeDev and 150 DPI output.

```sh
pnpm build
work=$(mktemp -d)
runtime="$HOME/.cache/codex-runtimes/codex-primary-runtime/dependencies"
word_skill="$HOME/.codex/plugins/cache/openai-primary-runtime/documents/26.905.11957/skills/documents"
node scripts/office-quality-relay/build-document-design.mjs "$work"
for file in "$work"/*.docx; do
  "$runtime/python/bin/python3.12" "$word_skill/render_docx.py" "$file" \
    --output_dir "${file%.docx}" --dpi 150 --emit_pdf
done
pnpm validate:ooxml "$work"
```

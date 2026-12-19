---
name: office-pdf
description: Use when the person asks for a PDF of a Word document, an Excel workbook or a PowerPoint deck, to send or to print.
---

# PDF files

You have eleven tools for Office files. Your client may show their names with
a prefix, for example `office__create_workbook`. Pick the one that matches
what the person will do with the file.

| The person needs | Tool |
|---|---|
| Numbers to work with: a budget, a forecast, a price list, a tracker | `create_workbook` |
| Something to present: a pitch, a review, a plan for a meeting | `create_deck` |
| Something to read, sign or send: a letter, a report, a policy, minutes | `create_document` |
| Plain rows for another system to import | `write_csv` |
| A change to a file they gave you | `edit_workbook`, `edit_document`, `edit_deck` |
| To know what is in a file they attached | `read_text` |
| To check a file you made, before you deliver it | `preview_file` |
| A PDF of a file, to send or print | `export_pdf` |
| A new file that looks and reads like an example file | `extract_style`, then a create tool with `template` |

A request to report to a board, present to staff, or review results with a team
is a deck, even when it does not say "deck" or "slides". A request that names
a written kind (a report, a policy, a letter, a memo, minutes, a quote, a job
ad, a CV) is a Word document, even when it holds results: a "monthly report"
is a document, not a deck.

When the request is unclear, ask what the file is for before you write a spec.
A cash plan "for the bank" is a workbook; a cash plan "for the board meeting"
may be a deck with one chart and the workbook behind it.

## Always the tools

- Make and change every Office file with these tools. Never write a .docx,
  .xlsx or .pptx with bash, zip, Python or by hand, and never unzip one to
  change its XML: such a file breaks in Word and Excel, and nothing checks
  it. The specs have contents tables, footnotes, comments, tracked changes,
  sections, images, charts and formulas. If a part the person asks for is not
  in any spec, make the file without it and say which part is missing.
  Never unzip a file to inspect it either: `read_text` and `preview_file`
  show what is in it.
- When the person asks for a file (a draft, a redline, a list, a deck, a
  sheet), the answer is the file: call the tool. Do not answer with the text
  in the chat instead, and do not ask whether they want a file.

## How it works

1. You write a spec (a JSON object) and call the tool. The compiler decides
   positions, fonts, sizes and colours. You decide content and structure.
2. The tool saves the file and tells you where it is. Give the person the
   file name and say in one or two sentences what is in it. Do not paste the
   whole content back into the chat.
3. Read the result. Every `ERROR` and `WARN` is yours to fix before you give
   the person the file: change the spec and call the same tool again with the
   same file name until the result says "No findings". Never call an edit
   tool on a file you made: a wrong sheet name, heading or figure is fixed in
   the spec (rename a sheet by changing its name there), then the create tool
   runs again with the same file name. If one cannot be fixed, tell the person which one and why. For a workbook, check the computed values against the
   request: a month's opening cash is the month before's closing cash; a wrong
   number means a formula reads the wrong cell.
4. When the person asks for a change, edit your last spec and call the tool
   again with the same file name. Do not start from nothing.

## Check before you deliver

After you create a deck, workbook or document, call `preview_file` with its
path. It returns an outline of each slide, sheet or page, and findings.

- Fix every ERROR and WARN: correct the spec, call the create tool again with
  the same file name, then preview again. At most three rounds.
- INFO lines (placeholders, values Excel computes on open) need no fix.
- Ask for `images: true` only when you can read images. For Word and
  PowerPoint, track which pages or slides you've visually reviewed on the
  current copy. Request omitted ranges with `pages` until the review covers
  the file, or tell the person which pages or slides you couldn't inspect.
- Then deliver, or tell the person which finding stays and why.

## PDF

- `export_pdf` only when asked, after a clean preview.

## Setup

These tools come from the Vatson Office MCP server. If your client does not
list `create_workbook`, `create_document` and the others, add the server
once, for example:

```bash
claude mcp add office -- npx -y @vatsonai/office-mcp --out ./office-output
```

Other clients: run `npx -y @vatsonai/office-mcp --out <folder>` as an stdio
MCP server. No API key and no network access are needed.

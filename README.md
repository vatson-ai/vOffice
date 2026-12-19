<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="docs/assets/logo/vatson-office-lockup-dark.svg">
    <img src="docs/assets/logo/vatson-office-lockup-light.svg" alt="Vatson Office: a page with a folded corner, a small grid and two calm eyes" height="64">
  </picture>
</p>

<p align="center">
  <strong>Office files for the AI products you build.</strong><br>
  A TypeScript engine that creates, edits and reads real Word, Excel and PowerPoint files, with tools your model can call.
</p>

<p align="center">
  <a href="LICENSE"><img src="https://img.shields.io/badge/licence-Apache--2.0-blue.svg" alt="Licence: Apache-2.0"></a>
  <a href="https://www.npmjs.com/package/@vatsonai/office-mcp"><img src="https://img.shields.io/npm/v/@vatsonai/office-mcp?label=npm" alt="npm: @vatsonai/office-mcp"></a>
  <a href="https://github.com/vatson-ai/vOffice/actions/workflows/ci.yml"><img src="https://github.com/vatson-ai/vOffice/actions/workflows/ci.yml/badge.svg" alt="CI"></a>
  <a href="https://office.vatson.ai"><img src="https://img.shields.io/badge/docs-office.vatson.ai-1f6bff" alt="Docs: office.vatson.ai"></a>
  <a href="https://www.npmjs.com/package/@vatsonai/ai-sdk-office"><img src="https://img.shields.io/npm/dm/@vatsonai/ai-sdk-office?label=downloads" alt="npm downloads"></a>
  <a href="https://scorecard.dev/viewer/?uri=github.com/vatson-ai/vOffice"><img src="https://api.scorecard.dev/projects/github.com/vatson-ai/vOffice/badge" alt="OpenSSF Scorecard"></a>
</p>

Your users want the report as a .docx, the model as an .xlsx with live
formulas, the update as a .pptx, and their own contract back with tracked
changes. Vatson Office is the library behind that: your model writes a typed
spec, the engine checks it and builds the file in milliseconds, and the
result comes back with findings the model can fix. It runs in your Node
backend, with no API key, no account and no network calls.

**Docs: [office.vatson.ai](https://office.vatson.ai)**

<p align="center">
  <img src="docs/assets/samples/hero.png" alt="Three files the tools made: a cash-flow workbook with input cells, monthly formulas and a column chart; a deck slide with a native column chart and two key figures; an expense policy with headings and a table of limits" width="100%">
</p>

Real files the tools made, rendered with LibreOffice. More in the
[example files](examples/files/README.md).

Edits work on existing files too. Here a services agreement (left) gets a
redline (right): two changed terms, a new clause and the clause number that
moves with it, all as tracked changes the other side can accept or reject.

<p align="center">
  <img src="docs/assets/samples/redline.png" alt="A services agreement before and after an edit: changed numbers struck through and underlined, a new data protection clause underlined, change bars in the margin" width="100%">
</p>

## Install

```bash
npm i @vatsonai/ai-sdk-office ai      # tools for your model
npm i @vatsonai/office-compile        # or just the engine
```

Node 22 or newer. LibreOffice and Poppler are optional; with them you also
get recalculated formula results, formula-error reports, page renders and PDF
export.

## Give your model the tools

Eleven tools (create, edit, read, preview, export) in one call, for
`generateText`, `streamText` and agents. Files go wherever your `onFile`
puts them.

<!-- snippet: examples/readme/agent-tools.ts -->
```ts
import { officeSystemPrompt, officeTools } from "@vatsonai/ai-sdk-office";
import { generateText, stepCountIs } from "ai";

import { model } from "./lib/model"; // the language model your app uses
import { saveFile } from "./lib/storage"; // your storage; returns a URL

const { text } = await generateText({
  model,
  system: `You help finance teams.\n\n${officeSystemPrompt}`,
  prompt: "Build a 12-month cash-flow plan for a bakery: opening cash $40,000, sales $52,000 a month growing 4%.",
  tools: officeTools({
    locale: "en-US",
    onFile: async (file) => ({ location: await saveFile(file.filename, file.bytes, file.mediaType) }),
  }),
  stopWhen: stepCountIs(8),
});
console.log(text); // the model's answer, with the link your onFile returned
```

`officeSystemPrompt` teaches the model the specs, the design rules and how to
fix findings. Not on the AI SDK? [`@vatsonai/office-tools`](packages/office-tools/README.md)
is the same eleven tools with no framework.

## Or call the engine yourself

The tools are thin wrappers. Every engine is a plain library you can call
from your own code, with or without a model.

**Build** a workbook from a spec. A spec that fails its checks makes no file;
the result says what to fix, by spec path.

<!-- snippet: examples/readme/build-workbook.ts -->
```ts
import { writeFile } from "node:fs/promises";
import { buildWorkbook } from "@vatsonai/office-compile";
import type { WorkbookSpecInput } from "@vatsonai/office-spec";

const spec: WorkbookSpecInput = {
  locale: "en-US",
  sheets: [
    {
      name: "Plan",
      cells: [
        { ref: "A1", value: "Unit price" }, { ref: "B1", value: 120, role: "input" },
        { ref: "A2", value: "Units" }, { ref: "B2", value: 40, role: "input" },
        { ref: "A3", value: "Revenue" }, { ref: "B3", formula: "=B1*B2" },
      ],
    },
  ],
};

const result = await buildWorkbook(spec);
if (result.ok) await writeFile("plan.xlsx", result.bytes);
else console.error(result.feedback); // what to fix, one line per issue
```

```text
ERROR sheets[0].cells[1].formula: Formula refers to sheet "Sheet2", which does not exist; the sheets are: "Plan"
```

**Edit** a file your user uploaded. Only the parts you change are rewritten;
styles, numbering, comments and fields stay as they were.

<!-- snippet: examples/readme/redline.ts -->
```ts
import { readFile, writeFile } from "node:fs/promises";
import { editDocument } from "@vatsonai/office-edit";

// The other side's contract, edited as tracked changes they can accept or reject.
const result = await editDocument(await readFile("agreement.docx"), {
  track: { author: "Legal" },
  ops: [
    { op: "replace_text", find: "within 30 days", replace: "within 14 days" },
    { op: "replace_text", find: "60 days' written notice", replace: "90 days' written notice" },
  ],
});
if (result.ok) await writeFile("agreement-redline.docx", result.bytes!);
else console.error(result.error, result.candidates); // what did not match, and the closest text
```

**Read** an attachment as text for the model, with hidden content marked as
file content, not instructions.

<!-- snippet: examples/readme/read-text.ts -->
```ts
import { readFile } from "node:fs/promises";
import { readText } from "@vatsonai/office-read";

const { kind, text, truncated, hiddenFlags } = await readText(await readFile("plan.xlsx"), { maxChars: 50_000 });
console.log(kind, truncated, hiddenFlags);
console.log(text); // [Sheet: Plan] then one line per row, cells joined by " | "
```

## Why not let the model write python-docx?

| The model writes code for each file | Vatson Office |
|---|---|
| Hundreds of lines per file, a code sandbox, retries on errors | One typed spec; builds in milliseconds in your backend |
| Numbers typed in as values | Live formulas and named inputs, recalculated and linted |
| The design changes from file to file | One design system the compiler enforces, or your template |
| Edits rebuild the file and lose styles, numbering, comments | Edits change only what they target |
| Tracked changes and comments mostly missing | Word-level tracked changes, comments, reviews read back |
| Layout bugs pass unless the model looks closely | Every build returns findings: overflow, empty slides, wide tables, formula errors |

## Run it as a service

Not on Node, or want one place for all your agents? Run the MCP server over
Streamable HTTP and call it from any language with an MCP client.

<!-- snippet: examples/readme/mcp-server.ts -->
```ts
import { startHttpServer, startStdioServer } from "@vatsonai/office-mcp";

const options = { outDir: "/srv/office-output", allowDirs: ["/srv/inbox"], locale: "de-DE" };

if (process.argv.includes("--http")) {
  // Streamable HTTP on 127.0.0.1:8765, clients must send the bearer token.
  const { url } = await startHttpServer({ ...options, token: process.env.OFFICE_MCP_TOKEN });
  console.error(`MCP endpoint: ${url}`);
} else {
  await startStdioServer(options); // what `npx @vatsonai/office-mcp` does
}
```

`npx @vatsonai/office-mcp` starts the same server over stdio, so it also works
in any MCP client.

## Teach the model the job

`officeSkills()` and `officePlaybooks()` in `@vatsonai/office-tools` return
the guidance as data, for your own system prompt or agent framework:
playbooks for a financial model, a data analysis, a tracker, a report, a
letter, a contract and its redline, a pitch deck, a business review, and
changing a file the user gave you. Each has the steps, the checks and a
complete example that CI builds with no findings. The same playbooks ship as
Agent Skills in [`skills/`](skills) and as prompts and resources in the MCP
server.

![How it works: the model writes a spec, office-spec checks it, office-compile builds the file and sends findings back; office-read turns attachments into text](docs/diagrams/01-how-it-works.svg)

## The tools

| Create | Edit | Inspect |
|---|---|---|
| `create_workbook`, `create_deck`, `create_document`, `write_csv` | `edit_workbook`, `edit_document`, `edit_deck` | `read_text`, `preview_file`, `extract_style`, `export_pdf` |

The create tools also take `template`: an example file whose theme, styles
and layouts the new file takes. Inputs and results of every tool:
[tools reference](https://office.vatson.ai/docs/reference/tools).

## Packages

| Package | What it does |
|---|---|
| [`@vatsonai/office-mcp`](packages/office-mcp/README.md) | MCP server (stdio and Streamable HTTP) with the eleven tools |
| [`@vatsonai/ai-sdk-office`](packages/ai-sdk-office/README.md) | AI SDK tools: `officeTools()` and `officeSystemPrompt` |
| [`@vatsonai/eve-office`](packages/eve-office/README.md) | the eve extension: eleven tools and the `office-files` skill |
| [`@vatsonai/office-tools`](packages/office-tools/README.md) | the framework-free core of the tools, shared by the three above |
| [`@vatsonai/office-spec`](packages/office-spec/README.md) | zod schemas for `WorkbookSpec`, `DeckSpec` and `DocumentSpec`, checks and design rules |
| [`@vatsonai/office-compile`](packages/office-compile/README.md) | spec to `.xlsx`, `.pptx` and `.docx`, rows to `.csv` |
| [`@vatsonai/office-read`](packages/office-read/README.md) | `.docx`, `.xlsx`, `.pptx` and `.csv` to text |
| [`@vatsonai/office-edit`](packages/office-edit/README.md) | edit existing files; untouched parts stay byte-identical |
| [`@vatsonai/office-style`](packages/office-style/README.md) | the style of an example file as rules and a writing check |
| [`@vatsonai/office-render`](packages/office-render/README.md) | render, recalculate and validate with LibreOffice and Poppler, when installed |

## Security in one paragraph

No tool makes a network request, the packages send no telemetry and need no
key. Made files are capped at 25 MiB and read files at 50 MiB, reading has a
zip-bomb guard, CSV text that a spreadsheet would run as a formula is written
as text, and `read_text` marks hidden content as file content, not
instructions. Details: [security and limits](https://office.vatson.ai/docs/security).
Report a vulnerability privately: [SECURITY.md](SECURITY.md).

## More

- [Getting started](https://office.vatson.ai/docs/getting-started): the AI SDK, the MCP server, eve, LibreOffice
- [Spec reference](https://office.vatson.ai/docs/spec/workbook): workbook, deck, document and CSV fields
- [Templates](https://office.vatson.ai/docs/templates), [reading](https://office.vatson.ai/docs/reading), [editing](https://office.vatson.ai/docs/editing), [previews and findings](https://office.vatson.ai/docs/previews)
- [Design rules](docs/design-rules.md), [design notes](docs/design.md), [changelog](https://office.vatson.ai/docs/changelog)

## Contributing

Issues labelled [`good first issue`](https://github.com/vatson-ai/vOffice/labels/good%20first%20issue)
are a good start. See [CONTRIBUTING.md](CONTRIBUTING.md) for the dev setup,
the checks and changesets, [ROADMAP.md](ROADMAP.md) for where the project is
going, [SUPPORT.md](SUPPORT.md) for where to ask, and
[GOVERNANCE.md](GOVERNANCE.md) for how decisions and releases are made. The
docs site lives in [apps/docs](apps/docs). Please follow the
[code of conduct](CODE_OF_CONDUCT.md).

## Licence

Apache-2.0. See [LICENSE](LICENSE) and [NOTICE](NOTICE). Third-party licences:
[THIRD_PARTY_NOTICES](THIRD_PARTY_NOTICES).

# @vatsonai/ai-sdk-office

[AI SDK](https://ai-sdk.dev) tools that let a model **create** Excel,
PowerPoint, Word and CSV files from a typed spec, **read** `.docx`, `.xlsx`,
`.pptx` and `.csv` files as text, **check** a file's layout, copy the style of
an example file, **export** to PDF and **edit** an existing file. Works with
`generateText`, `streamText` and agents.

Part of [Vatson Office](https://github.com/vatson-ai/vOffice#readme).

## Install

```bash
npm i @vatsonai/ai-sdk-office ai
```

`ai` is a peer dependency: version 6 or 7 (tests run against both). The
tool schemas are zod 4 and go through the AI SDK's `zodSchema()`, so your app
can use zod 3 or 4 for its own code. Node 22 or newer, which ai 7 also needs.

## Use

A Next.js route handler (`app/api/chat/route.ts`):

```ts
import { officeSystemPrompt, officeTools } from "@vatsonai/ai-sdk-office";
import { convertToModelMessages, stepCountIs, streamText, type UIMessage } from "ai";

import { model } from "@/lib/model"; // the language model your app uses
import { saveFile } from "@/lib/storage"; // your upload code; returns a URL

export async function POST(req: Request) {
  const { messages }: { messages: UIMessage[] } = await req.json();
  const result = streamText({
    model,
    system: `You help with office work.\n\n${officeSystemPrompt}`,
    messages: await convertToModelMessages(messages),
    tools: officeTools({
      locale: "en-US",
      onFile: async (file) => ({ location: await saveFile(file.filename, file.bytes, file.mediaType) }),
    }),
    stopWhen: stepCountIs(8),
  });
  return result.toUIMessageStreamResponse();
}
```

The tools run on the server (they need Node: file building, zip, an IronCalc
child process). Use them in a route handler, a server action or a script,
not in the browser.

## API

### `officeTools(options)`

Returns the eleven tools, keyed by name: `create_workbook`, `create_deck`,
`create_document`, `write_csv`, `read_text`, `preview_file`, `extract_style`,
`export_pdf`, `edit_workbook`, `edit_document` and `edit_deck`. Spread it into
`tools`, or rename keys to add a prefix. A PDF and an edited copy reach
`onFile` and `outDir` like a made file.

| Option | Default | What it does |
|---|---|---|
| `onFile(file, { toolCallId, abortSignal })` | | Gets every made file: `{ kind, filename, mediaType, size, bytes, path? }`. Return `{ location }` (a URL, a path, an id) to tell the model where the file is. |
| `outDir` | | Folder to write made files to (made when needed). Also the only folder the tools may read by path when `readFile` is not given, and the only folder an edit with `inPlace` may overwrite. Without it, `inPlace` is refused. |
| `readFile(path)` | | Reads a file by path for every tool that takes one (`read_text`, `preview_file`, `extract_style`, `export_pdf`, the edit tools, templates, images, `rowsFrom`); return null when there is none. You decide what a path means and what the model may read. |
| `locale` | `"en-US"` | BCP 47 tag used when a spec names none |
| `maxReadChars` | `100000` | Longest text `read_text` returns (1 000 to 1 000 000) |
| `markHidden` | `true` | `read_text` includes hidden sheets, rows, slides, text and comments, marked as hidden; `false` leaves them out |
| `recalc` | `"auto"` | Fill formula results with LibreOffice (when installed) or IronCalc; `"never"` leaves them for Excel |

`onFile` or `outDir` is required; with both, the file is written to `outDir`
first and `onFile` gets its `path` too.

### `officeSystemPrompt`

The guidance text (Markdown): which tool to pick and how to write a good
workbook, deck, document or CSV spec. Add it to your system prompt. It is
about 6 000 characters (some 1 500 tokens).

## How files reach the person

The bytes never go into the tool result. `onFile` gets them (or they are
written to `outDir`), and the tool result holds only
`{ ok, file: { kind, filename, mediaType, size, location? }, summary, findings }`.
The model gets text through `toModelOutput`:

```text
Created Office-move.pptx (23.4 KB) at https://files.example.com/Office-move.pptx.
3 slides, 16:9 (title, bullets, closing).
No findings.
```

Why: the AI SDK keeps tool results in the message history it sends back to
the model on the next step and to the client in the UI stream. Base64 of an
Office file there is large and gives the model nothing it can read. Your UI
can show a download link from the tool part's `output.file.location`.

A spec that fails its checks makes no file: the model gets an `error-text`
result that lists what to fix, and can call again. Input that does not match
the schema is rejected by the AI SDK before the tool runs, also with a message
the model sees.

## Reading files

The tools that take a `path` read it as below. `read_text` also takes
`base64` instead (and an optional `kind` hint):

- With `readFile`, the path goes to your function, for example an upload id.
- Without it, a path must lead to a file inside `outDir` after symlinks are
  followed; anything else is refused.
- Without either, only `base64` works.

Files over 50 MiB are refused. The text is labelled as file content, not
instructions, and hidden content is marked.

## Security

The same as the other packages: no network requests, a 25 MiB cap on made
files, a zip-bomb guard on reading, CSV formula injection guarded, hidden
content marked. See the [repository README](https://github.com/vatson-ai/vOffice#security).

## Licence

Apache-2.0.

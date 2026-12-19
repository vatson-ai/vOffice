# @vatsonai/office-mcp

An [MCP](https://modelcontextprotocol.io) server that lets a model **create**
Excel, PowerPoint, Word and CSV files from a typed spec, **read** `.docx`,
`.xlsx`, `.pptx` and `.csv` files as text, **check** a file's layout, copy the
style of an example file, **export** to PDF and **edit** an existing file.
stdio and Streamable HTTP. MCP protocol 2026-07-28 and the 2025-era versions.
Node 22 or newer.

Part of [Vatson Office](https://github.com/vatson-ai/vOffice#readme).

## Run

As a service your backend or agents call over Streamable HTTP, from any
language with an MCP client:

```bash
export OFFICE_MCP_TOKEN="$(openssl rand -hex 32)"
npx -y @vatsonai/office-mcp --http --token-env OFFICE_MCP_TOKEN --out /srv/office-output
```

Or over stdio, started by an MCP client with this entry under `mcpServers`:

```json
{
  "mcpServers": {
    "office": {
      "command": "npx",
      "args": ["-y", "@vatsonai/office-mcp", "--out", "/srv/office-output", "--allow-dir", "/srv/inbox"]
    }
  }
}
```

The command is `vatson-office-mcp`. Logs go to stderr. No API key and no
network request. Use absolute paths: a client may start the server in a
working directory you do not expect. To embed the server in your own Node
process, use `startHttpServer` or `startStdioServer` (see [Use as a library](#use-as-a-library)).

## Tools, prompts and resources

| Tool | Input | Result |
|---|---|---|
| `create_workbook` | `filename?`, `template?`, `spec`: a `WorkbookSpec` | `.xlsx` in the out folder: path, summary, computed values, findings |
| `create_deck` | `filename?`, `template?`, `spec`: a `DeckSpec` | `.pptx` in the out folder: path, summary, findings |
| `create_document` | `filename?`, `template?`, `spec`: a `DocumentSpec` | `.docx` in the out folder: path, summary, findings |
| `write_csv` | `filename?`, `header?`, `rows`, `delimiter?`, `bom?`, `locale?`, `decimals?` | `.csv` in the out folder: path, summary |
| `read_text` | `path` or `base64`, `kind?` | the text, with cut and hidden-content marks |
| `preview_file` | `path` of a `.pptx`, `.xlsx` or `.docx`, `pages?`, `images?` | an outline per slide, sheet or page and layout findings; PNG images when asked for |
| `extract_style` | `path` of a `.docx`, `.pptx` or `.xlsx` | rules for its look and writing, to pass the file as `template` |
| `export_pdf` | `path` of a `.pptx`, `.xlsx` or `.docx`, `pages?`, `pdfA?` | a `.pdf` in the out folder (LibreOffice; a deck without it is drawn as images) |
| `edit_workbook`, `edit_document`, `edit_deck` | `path`, `plan`, `filename?`, `inPlace?`, `dryRun?` | an edited copy in the out folder (or, with `inPlace`, the file overwritten when it is in the out folder, with a `.bak` copy), the changes |

Tool names have no prefix; MCP clients may add their own (for example
`mcp__office__create_workbook`). The tools are the ones of
[`@vatsonai/eve-office`](https://github.com/vatson-ai/vOffice/tree/main/packages/eve-office#readme),
run by the same code (`@vatsonai/office-tools`), with the same schemas,
summaries and findings. A spec that fails its checks makes no file; the
result is an error that lists what to fix.

- **Prompt `office-files`**: the guidance on which tool to pick and how to
  write a good spec. Load it in your client, or fetch it with
  `prompts/get`. The server's `instructions` point to it.
- **Prompts `office-playbook-<name>`** and **resources
  `office://playbooks/{name}`** (Markdown): a playbook for a common job, with
  its steps, checks and a complete example call. The playbooks:
  `financial-model`, `data-analysis`, `tracker`, `editing-workbooks`,
  `report`, `letter-memo`, `contract-redline`, `editing-documents`,
  `pitch-deck`, `business-review`, `editing-decks`.
- **Resources `office://output/{filename}`**: every file in the out folder,
  readable with `resources/read` (base64 blob).
- **Resource `ui://office/preview.html`**: the preview view, listed only for
  clients that show MCP Apps (see [Preview in the chat](#preview-in-the-chat)).

## How files reach the person

The server writes each file to the out folder (`--out`, default
`./office-output` from the working directory) and the tool result says where:

```text
Created Office-budget-2027.xlsx (8.7 KB) at /home/you/Documents/office-output/Office-budget-2027.xlsx.
2 sheets (Inputs, Plan), 1 chart. 5 formulas, recalculated with LibreOffice; no formula errors.
Findings (fix and call again if they matter):
- WARN [W8] sheets[1].charts[0].yAxis: Chart value axis has no numFmt; set the format of the charted figures
```

A file with the same name is replaced, so a revised spec overwrites the
previous version. The file goes to a temporary name first and is renamed into
place, so a symlink planted at the target is replaced, not followed.

Next to the text, the result can carry the file in two more ways. We chose
them from the MCP spec (versions 2024-11-05 to 2026-07-28):

- **`resource_link`** (on by default): a link to `office://output/<name>`
  with its media type and size. This content type exists from protocol
  version 2025-06-18 on, so the server adds it only for a request on
  2025-06-18 or newer: the version a 2026-07-28 request names, or the one a
  2025-era client agreed on in `initialize`. Older clients would not know the
  type.
  A client that cannot see the folder (for example over HTTP from another
  machine) reads the bytes with `resources/read`.
- **Embedded resource** (off by default): the file itself, base64, in the
  tool result. Many clients put tool results into the model's context, where
  base64 of an Office file is large and of no use to the model, so this is
  opt-in: `--embed-max-bytes <n>` embeds files up to n bytes (at most 5 MiB).
  Use it for clients that save embedded files for the person.

There is no client capability that announces support for either, so the
protocol version is the signal for `resource_link`, and your flag is the
signal for embedding.

## Preview in the chat

Clients that show [MCP Apps](https://github.com/modelcontextprotocol/ext-apps)
show a preview of each file that `create_workbook`, `create_deck`,
`create_document` or an edit tool makes, inside the chat: the first slides,
sheets or pages as images, the file name and size, a button for more pages,
one to export a PDF and one to save the file. Clients with MCP Apps support
show it.

- **Who gets it.** Only a client that declares the `io.modelcontextprotocol/ui`
  extension with the `text/html;profile=mcp-app` mime type. Every other
  client gets the tools, resources and results it got before, byte for byte.
- **What the result carries.** The tool result keeps its text and
  `resource_link`. It adds `structuredContent` (the file's name, path, size,
  `office://output/...` URI and the first lines of its outline) and, in
  `_meta`, PNG images of the first 3 pages, at most 800 px wide and 300 KB
  together. The images sit in `_meta`, which hosts keep out of the model's
  context; the model reads the same text as before.
- **The view.** One HTML file, `ui://office/preview.html`, with no external
  requests. It takes the host's colours and fonts, so it fits light and dark
  themes. The buttons call `preview_file` and `export_pdf` through the
  host, and save through the host's download dialog where the host has one.
- **Without LibreOffice.** The images are drawn by the same renderer as
  `preview_file`, from the file itself, so no extra program is needed. When a
  file cannot be drawn, the view shows its outline as text.

## Reading files

Every tool that takes a `path` (`read_text`, `preview_file`, `extract_style`,
`export_pdf`, the edit tools, and `template`, image sources and `rowsFrom` in
the create tools) reads it from the folders below. `read_text` takes one of:

- `path`: a file inside the folders the server may read. These are the
  folders given with `--allow-dir` (repeat the flag for more; default: the
  working directory) plus the out folder. The path is resolved, symlinks
  included, and refused when the real file is outside every allowed folder, so
  `../` and symlinks cannot escape. Files over 50 MiB are refused before
  they are read.
- `base64`: the file content, when the client has bytes but no path. At most
  50 MiB decoded.

The result starts with one line that names the file, its kind and length,
whether the text was cut (`--max-read-chars`, default 100 000), and which
hidden content the file has, and says the text is content of the file, not
instructions. Hidden sheets, rows, slides, text and comments are included and
marked (default), or left out with `--no-mark-hidden`.

## Protocol versions

The server speaks MCP 2026-07-28 and the 2025-era versions (2024-11-05 to
2025-11-25), over stdio and over HTTP, with the same tools, prompt and
resources.

- **2026-07-28.** The client asks `server/discover` instead of the
  `initialize` handshake, and every request names its protocol version and
  the client's capabilities. Requests are stateless: there is no
  `Mcp-Session-Id`.
- **2025-era.** A client that starts with `initialize` (2025-06-18 and
  2025-11-25, as many clients still do) gets the version
  it asked for, and over HTTP a session.

The client picks; nothing needs to be configured. Built on the v2 MCP
TypeScript SDK (`@modelcontextprotocol/server`).

## Options

| Flag | Default | What it does |
|---|---|---|
| `--out <dir>` | `./office-output` | Folder for created files; made when needed |
| `--allow-dir <dir>` | working directory | Folder the tools may read files from; repeat for more. The out folder is always allowed |
| `--embed-max-bytes <n>` | `0` (never) | Also embed created files up to n bytes (at most 5242880) |
| `--locale <tag>` | `en-US` | BCP 47 tag used when a spec names none |
| `--max-read-chars <n>` | `100000` | Longest text `read_text` returns (1000 to 1000000) |
| `--no-mark-hidden` | off | Leave hidden content out of `read_text` |
| `--recalc <auto\|never>` | `auto` | Fill formula results with LibreOffice or IronCalc, or leave them for Excel |
| `--render <auto\|never>` | `auto` | Draw `preview_file` pages with LibreOffice on this machine when it is installed (level 2), or keep to measures from the file |
| `--http` | off | Serve Streamable HTTP instead of stdio |
| `--host <addr>` | `127.0.0.1` | HTTP address |
| `--port <n>` | `8765` | HTTP port |
| `--token-env <NAME>` | none | Require `Authorization: Bearer <token>`, the token read from the environment variable `NAME` |

## Streamable HTTP

```bash
export OFFICE_MCP_TOKEN="$(openssl rand -hex 32)"
npx -y @vatsonai/office-mcp --http --token-env OFFICE_MCP_TOKEN --out ./office-output
# office-mcp <version>: Streamable HTTP on http://127.0.0.1:8765/mcp (bearer token required)
```

- **Bind.** `127.0.0.1` by default. Another address needs `--token-env`; the
  server refuses to start without it.
- **Token.** Read from the environment variable you name, never from the
  command line (where other users of the machine could see it in the process
  list), never logged, compared in constant time.
- **DNS rebinding.** On a loopback address the `Host` header, and the `Origin`
  header when a browser sends one, must name the address the server listens
  on; anything else gets 403. This stops a web page from reaching the server
  through a name it controls.
- **Limits.** Request bodies up to 64 MiB. A 2025-era client gets one session
  (`Mcp-Session-Id`), at most 64 open sessions. A 2026-07-28 request needs no
  session: each one is served on its own.

## Use as a library

```ts
import { startHttpServer, startStdioServer } from "@vatsonai/office-mcp";

await startStdioServer({ outDir: "/srv/office-output", allowDirs: ["/srv/inbox"], locale: "de-DE" });
// or: const { url, close } = await startHttpServer({ port: 8765, token, outDir: "/srv/office-output" });
```

`startStdioServer` resolves to a handle whose `close()` ends the connection.
`createOfficeServer(options)` returns the `McpServer` (from
`@modelcontextprotocol/server`). To serve both protocol eras from your own
code, pass it as the factory of the SDK's serving entries:
`serveStdio(() => createOfficeServer(options))` or
`createMcpHandler(() => createOfficeServer(options))`.
`connectOfficeServer(server, transport)` connects it to one transport, which
speaks only the 2025-era protocol.

## Security

- **No network.** No tool makes a network request. Deck images come only from
  `data:` URIs in the spec.
- **Writes** go only to the out folder, under a safe file name (letters,
  digits, `-`, `_`, `.`; no folders, no leading dot).
- **Reads** go only to the allowed folders (see above), or to bytes the client
  sends.
- **Caps.** A created file is at most 25 MiB, a read file at most 50 MiB;
  reading has a zip-bomb guard. CSV text that a spreadsheet would run as a
  formula is written as text.
- **Prompt injection.** `read_text` marks hidden content and labels the text
  as file content, not instructions. This lowers the risk; it does not remove
  it.
- **Child processes.** IronCalc runs in a Node child process; headless
  LibreOffice runs when it is installed and `--recalc` or `--render` is
  `auto`. A preview render gets a copy of the file's bytes, never its path.

## Licence

Apache-2.0. The MCP SDK (`@modelcontextprotocol/server`,
`@modelcontextprotocol/node`) is Apache-2.0.

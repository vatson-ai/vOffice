// Pack check: packs every package, installs the tarballs into an empty temp
// project with npm, and imports them from plain Node ESM there. The sample
// compiles one workbook, one deck and one document, and reads the document
// back and checks the bytes are a valid package. On Node 24 or newer it also
// installs the eve-office tarball with eve in a second empty project, mounts
// it in a minimal agent, checks `eve info` lists the six tools, and runs one
// offline eval (scripted model) that makes a deck and a workbook through the
// agent's own build. It also starts the office-mcp command from the installed
// tarball, connects a 2025-era and a 2026-07-28 MCP client over stdio and
// calls two tools, then reads the MCP Apps preview view as a client that shows
// apps, and on
// Node 24 installs ai-sdk-office with ai and runs one tool. Run after `pnpm build`. Usage: node scripts/pack-check.mjs [--keep]

import { execFileSync } from "node:child_process";
import { mkdtempSync, readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";

const root = fileURLToPath(new URL("..", import.meta.url));
const packages = ["office-spec", "office-render", "office-read", "office-style", "office-compile", "office-edit", "office-tools", "office-mcp"];
// PACK_CHECK_EVE_VERSION picks the eve release the agent installs, e.g. 1.0.0 (oldest supported) or latest.
const EVE_VERSION = process.env.PACK_CHECK_EVE_VERSION || "1.3.0";
const work = mkdtempSync(join(tmpdir(), "office-pack-check-"));
/** Packs packages/<name> into the work folder and returns the tarball path. */
function pack(name) {
  run("pnpm", ["pack", "--pack-destination", work], join(root, "packages", name));
  const file = readdirSync(work).find((f) => f.startsWith(`vatsonai-${name}-`) && f.endsWith(".tgz"));
  if (!file) throw new Error(`no tarball for ${name}`);
  return join(work, file);
}

const run = (cmd, args, cwd) => execFileSync(cmd, args, { cwd, stdio: ["ignore", "pipe", "inherit"], encoding: "utf8" });

try {
  const tarballs = packages.map(pack);

  const app = join(work, "app");
  run("mkdir", ["-p", app]);
  writeFileSync(join(app, "package.json"), JSON.stringify({ name: "pack-check-app", private: true, type: "module" }));
  // The MCP client the office-mcp check below talks through, at the version office-mcp tests with.
  const mcpClient = JSON.parse(readFileSync(join(root, "packages", "office-mcp", "package.json"), "utf8")).devDependencies["@modelcontextprotocol/client"];
  run("npm", ["install", "--no-audit", "--no-fund", "--loglevel=error", ...tarballs, `@modelcontextprotocol/client@${mcpClient}`], app);
  process.stdout.write(run("npm", ["audit", "--omit=dev"], app));

  writeFileSync(
    join(app, "sample.mjs"),
    `
import { EXAMPLE_DECK_SPEC, EXAMPLE_DOCUMENT_SPEC, EXAMPLE_WORKBOOK_SPEC, localeTag } from "@vatsonai/office-spec";
import { buildDeck, buildDocument, buildWorkbook } from "@vatsonai/office-compile";
import { validatePackage } from "@vatsonai/office-render";
import { readText } from "@vatsonai/office-read";
import { describeStyle, extractStyle } from "@vatsonai/office-style";
import { editDocument } from "@vatsonai/office-edit";

const book = await buildWorkbook(EXAMPLE_WORKBOOK_SPEC, { recalc: "never" });
if (!book.ok) throw new Error("workbook rejected: " + book.feedback);
const deck = await buildDeck({
  ...EXAMPLE_DECK_SPEC,
  slides: [...EXAMPLE_DECK_SPEC.slides, {
    kind: "imageText", title: "Bundled image parser", body: "A PNG embedded from the installed package.",
    image: { src: "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aZ1sAAAAASUVORK5CYII=", alt: "One pixel PNG" },
  }],
}, { render: "never" });
if (!deck.ok) throw new Error("deck rejected: " + deck.feedback);
if (deck.warnings.some((warning) => warning.path === "slides[" + EXAMPLE_DECK_SPEC.slides.length + "].image.src")) throw new Error("bundled image parser failed: " + deck.feedback);
const doc = await buildDocument(EXAMPLE_DOCUMENT_SPEC);
if (!doc.ok) throw new Error("document rejected: " + doc.feedback);
const xlsx = await validatePackage(book.bytes, "xlsx");
const pptx = await validatePackage(deck.bytes, "pptx");
const docx = await validatePackage(doc.bytes, "docx");
if (xlsx.issues.length || pptx.issues.length || docx.issues.length) throw new Error(JSON.stringify({ xlsx: xlsx.issues, pptx: pptx.issues, docx: docx.issues }));
const read = await readText(doc.bytes);
if (!read.text.includes("Supplier review 2026")) throw new Error("office-read did not find the document title");
const profile = extractStyle(doc.bytes);
if (profile.kind !== "docx" || describeStyle(profile).length === 0) throw new Error("office-style did not profile the document");
const templated = await buildDocument(EXAMPLE_DOCUMENT_SPEC, { template: doc.bytes });
if (!templated.ok || (await validatePackage(templated.bytes, "docx")).issues.length) throw new Error("template build failed");
const edited = await editDocument(doc.bytes, { ops: [{ op: "replace_text", find: "Supplier review 2026", replace: "Supplier review" }] });
if (!edited.ok || !(await readText(edited.bytes)).text.includes("Supplier review")) throw new Error("office-edit did not edit the document");
console.log(JSON.stringify({
  node: process.version,
  defaultLocale: localeTag(undefined),
  xlsxBytes: book.bytes.length,
  cachedValuesBy: book.cachedValuesBy,
  pptxBytes: deck.bytes.length,
  docxBytes: doc.bytes.length,
  readChars: read.text.length,
}));
`,
  );
  process.stdout.write(run(process.execPath, ["sample.mjs"], app));

  writeFileSync(
    join(app, "mcp.mjs"),
    `
import { existsSync } from "node:fs";
import { Client } from "@modelcontextprotocol/client";
import { StdioClientTransport } from "@modelcontextprotocol/client/stdio";

const command = { command: "node_modules/.bin/vatson-office-mcp", args: ["--out", "mcp-out", "--recalc", "never"], stderr: "inherit" };
// A 2025-era client (initialize) first, then a 2026-07-28 one (server/discover).
const legacy = new Client({ name: "pack-check", version: "0.0.0" });
await legacy.connect(new StdioClientTransport(command));
if (legacy.getProtocolEra() !== "legacy" || (await legacy.listTools()).tools.length !== 11) throw new Error("office-mcp: the 2025-era handshake failed");
await legacy.close();
const client = new Client({ name: "pack-check", version: "0.0.0" }, { versionNegotiation: { mode: { pin: "2026-07-28" } } });
await client.connect(new StdioClientTransport(command));
const { tools } = await client.listTools();
if (tools.length !== 11) throw new Error("office-mcp lists " + tools.length + " tools");
const csv = await client.callTool({ name: "write_csv", arguments: { header: ["A"], rows: [[1]] } });
const doc = await client.callTool({ name: "create_document", arguments: { spec: { title: "Pack check", blocks: [{ kind: "paragraph", text: "From npm." }] } } });
if (csv.isError || doc.isError || !existsSync("mcp-out/data.csv") || !existsSync("mcp-out/Pack-check.docx")) throw new Error("office-mcp did not make the files: " + JSON.stringify([csv, doc]));
const read = await client.callTool({ name: "read_text", arguments: { path: "mcp-out/Pack-check.docx" } });
if (!read.content[0].text.includes("From npm.")) throw new Error("office-mcp read_text: " + JSON.stringify(read));
await client.close();
// A client that shows MCP Apps gets the preview view, read from the tarball's dist.
const apps = new Client({ name: "pack-check", version: "0.0.0" }, { capabilities: { extensions: { "io.modelcontextprotocol/ui": { mimeTypes: ["text/html;profile=mcp-app"] } } }, versionNegotiation: { mode: { pin: "2026-07-28" } } });
await apps.connect(new StdioClientTransport(command));
const view = (await apps.readResource({ uri: "ui://office/preview.html" })).contents[0];
if (view.mimeType !== "text/html;profile=mcp-app" || !view.text.includes("ui/initialize")) throw new Error("office-mcp preview view: " + JSON.stringify(view).slice(0, 200));
const shown = await apps.callTool({ name: "create_document", arguments: { filename: "Pack check app", spec: { title: "Pack check", blocks: [{ kind: "paragraph", text: "From npm." }] } } });
if (!shown.structuredContent?.file || !shown._meta?.["office/previews"]?.length) throw new Error("office-mcp preview data: " + JSON.stringify(shown).slice(0, 300));
await apps.close();
console.log(JSON.stringify({ mcpTools: tools.length, mcp: "passed" }));
`,
  );
  process.stdout.write(run(process.execPath, ["mcp.mjs"], app));

  let checked = packages.length;
  if (Number(process.versions.node.split(".")[0]) >= 24) {
    const extension = pack("eve-office");
    // The tarball must hold the build made with the package's own eve (the oldest supported
    // release), not a rebuild by a newer agent's `eve dev` in this workspace.
    const pinned = JSON.parse(readFileSync(join(root, "packages", "eve-office", "package.json"), "utf8")).devDependencies.eve;
    const manifest = JSON.parse(run("tar", ["-xOzf", extension, "package/dist/extension/_manifest.json"], work));
    if (manifest.builtWithEve !== pinned) throw new Error(`eve-office tarball built with eve ${manifest.builtWithEve}, expected ${pinned}`);
    checkEveAgent(join(work, "agent"), [...tarballs, extension]);
    checked++;
    checkAiSdk(join(work, "ai-sdk"), [...tarballs, pack("ai-sdk-office")]);
    checked++;
  } else {
    console.log("eve-office and ai-sdk-office skipped: checked on Node 24 or newer");
  }
  console.log(`pack check passed (${checked} packages) in ${work}`);
} finally {
  if (!process.argv.includes("--keep")) rmSync(work, { recursive: true, force: true });
}

/** Installs eve-office from its tarball next to eve, mounts it and drives it offline. */
function checkEveAgent(dir, tarballs) {
  const files = {
    "package.json": JSON.stringify({ name: "pack-check-agent", private: true, type: "module" }),
    "agent/agent.ts": `import { defineAgent } from "eve";
import { mockModel } from "eve/evals";

const deck = { title: "Pack check", slides: [{ kind: "title", title: "Pack check" }, { kind: "bullets", title: "It works from npm", bullets: ["One", "Two"] }] };
const book = { sheets: [{ name: "Sheet1", cells: [{ ref: "A1", value: 2 }, { ref: "A2", formula: "A1*3" }] }] };

export default defineAgent({
  model: mockModel(({ lastUserMessage, toolResults }) => {
    if (toolResults.length > 0) return "done";
    if (lastUserMessage?.includes("deck")) return { toolCalls: [{ name: "office__create_deck", input: { spec: deck } }] };
    return { toolCalls: [{ name: "office__create_workbook", input: { spec: book } }] };
  }),
});
`,
    "agent/instructions.md": "Make the Office files the person asks for.\n",
    "agent/extensions/office.ts": `import office from "@vatsonai/eve-office";\n\nexport default office({});\n`,
    "agent/channels/eve.ts": `import { localDev } from "eve/channels/auth";\nimport { eveChannel } from "eve/channels/eve";\n\nexport default eveChannel({ auth: [localDev()] });\n`,
    "evals/evals.config.ts": `import { defineEvalConfig } from "eve/evals";\n\nexport default defineEvalConfig({});\n`,
    "evals/files.eval.ts": `import { defineEval } from "eve/evals";

const made = (v: unknown) => (v as { ok?: boolean; file?: { size: number } }).ok === true && ((v as { file: { size: number } }).file.size > 0);

export default defineEval({
  async test(t) {
    await t.send("deck");
    await t.send("workbook");
    t.succeeded();
    t.calledTool("office__create_deck", { output: made, count: 1 });
    t.calledTool("office__create_workbook", { output: made, count: 1 });
  },
});
`,
  };
  for (const [path, text] of Object.entries(files)) {
    run("mkdir", ["-p", join(dir, path, "..")]);
    writeFileSync(join(dir, path), text);
  }
  run("npm", ["install", "--no-audit", "--no-fund", "--loglevel=error", ...tarballs, `eve@${EVE_VERSION}`, "ai@^7.0.172", "zod@^4.6.7", "just-bash@^3.6.1"], dir);
  const env = { ...process.env, EVE_TELEMETRY_DISABLED: "1" };
  delete env.NODE_ENV;
  const eve = join(dir, "node_modules", ".bin", "eve");
  const infoText = execFileSync(eve, ["info", "--json"], { cwd: dir, env, encoding: "utf8", stdio: ["ignore", "pipe", "inherit"], maxBuffer: 64 * 1024 * 1024 });
  const info = JSON.parse(infoText.slice(infoText.indexOf("{")));
  const tools = info.tools.filter((t) => t.startsWith("office__")).sort();
  const expected = ["office__create_deck", "office__create_document", "office__create_workbook", "office__edit_deck", "office__edit_document", "office__edit_workbook", "office__export_pdf", "office__extract_style", "office__preview_file", "office__read_text", "office__write_csv"];
  if (JSON.stringify(tools) !== JSON.stringify(expected)) throw new Error(`eve info lists ${JSON.stringify(tools)}`);
  const evalText = execFileSync(eve, ["eval", "--json"], { cwd: dir, env, encoding: "utf8", stdio: ["ignore", "pipe", "inherit"], maxBuffer: 256 * 1024 * 1024 });
  const report = JSON.parse(evalText.slice(evalText.indexOf("\n{") + 1));
  if (report.passed !== 1 || report.failed !== 0) throw new Error(`eve eval: ${report.passed} passed, ${report.failed} failed`);
  console.log(JSON.stringify({ agentEve: EVE_VERSION, tools: tools.length, eval: "passed" }));
}

/** Installs ai-sdk-office from its tarball next to ai and runs one tool. */
function checkAiSdk(dir, tarballs) {
  run("mkdir", ["-p", dir]);
  writeFileSync(join(dir, "package.json"), JSON.stringify({ name: "pack-check-ai-sdk", private: true, type: "module" }));
  run("npm", ["install", "--no-audit", "--no-fund", "--loglevel=error", ...tarballs, "ai@^7.0.179"], dir);
  writeFileSync(
    join(dir, "tool.mjs"),
    `
import { officeSystemPrompt, officeTools } from "@vatsonai/ai-sdk-office";

const files = [];
const tools = officeTools({ recalc: "never", onFile: (file) => { files.push(file); return { location: "memory:" + file.filename }; } });
const out = await tools.create_workbook.execute(
  { spec: { sheets: [{ name: "Sheet1", cells: [{ ref: "A1", value: 2 }, { ref: "A2", formula: "A1*3" }] }] } },
  { toolCallId: "pack-check", messages: [] },
);
if (!out.ok || files.length !== 1 || files[0].bytes.length === 0) throw new Error("ai-sdk-office: " + JSON.stringify(out));
if (!officeSystemPrompt.includes("# Office files")) throw new Error("ai-sdk-office: no system prompt");
console.log(JSON.stringify({ aiSdk: "passed", file: out.file.filename, size: out.file.size }));
`,
  );
  process.stdout.write(run(process.execPath, ["tool.mjs"], dir));
}

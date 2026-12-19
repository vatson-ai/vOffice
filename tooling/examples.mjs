// Example files gallery: real .xlsx, .pptx, .docx and .csv files made by the
// eve-office tools, each with its brief, its spec (the tool input), PNG
// previews and a README. Writes examples/files/<slug>/ and examples/files/README.md.
//
// Usage (after `pnpm build`; needs LibreOffice and Poppler for the previews):
//   pnpm examples            deterministic examples from tooling/example-specs.mjs
//   pnpm examples --live     model-made examples: runs the fixture agent's live
//                            eval (live/files) on the model named in
//                            EXAMPLES_MODEL (a gateway model id). Needs
//                            AI_GATEWAY_API_KEY in the environment, or
//                            EXAMPLES_ENV_FILE=<path of a .env file holding it>;
//                            the key is read into the child process env only.
//   pnpm examples --respec   rebuild the model-made examples from their committed
//                            spec.json (the model's tool input) with the current
//                            engine, keeping the date and brief
//   pnpm examples --docs     rewrite the READMEs only, from the committed files
//
// Slides are rendered at 100 dpi; sheets and pages at 150 dpi, cropped to
// their content and scaled to at most 1400 pixels wide. Every preview gets a
// thin grey border and a 256-colour palette (tooling/preview-image.py, which
// needs python3 with Pillow).

import { execFile } from "node:child_process";
import { mkdir, mkdtemp, readFile, readdir, rm, stat, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";
import { promisify } from "node:util";

import { deterministicExamples, exampleNotes, liveBriefs } from "./example-specs.mjs";

const run = promisify(execFile);
const root = fileURLToPath(new URL("..", import.meta.url));
const filesDir = join(root, "examples/files");
const agentDir = join(root, "examples/fixture-agent");
const DPI = { pptx: 100, xlsx: 150, docx: 150, csv: 150 };
const MAX_WIDTH = 1400;
const FRAME = { pptx: "slide", xlsx: "sheet", csv: "sheet", docx: "page" };
const MAX_PAGES = { xlsx: 2, docx: 2, csv: 1, pptx: Infinity };
const TYPE_NAME = { xlsx: "Excel workbook", pptx: "PowerPoint deck", docx: "Word document", csv: "CSV file" };

const args = new Set(process.argv.slice(2));
const mode = args.has("--live") ? "live" : args.has("--respec") ? "respec" : args.has("--docs") ? "docs" : "spec";

/** A sandbox stand-in that writes the tool's file into a temporary folder. */
async function diskSandbox() {
  const dir = await mkdtemp(join(tmpdir(), "office-examples-"));
  const resolvePath = (p) => (p.startsWith("/") ? p : `/workspace/${p}`);
  return {
    dir,
    resolvePath,
    async writeBinaryFile({ path, content }) {
      const target = join(dir, resolvePath(path));
      await mkdir(dirname(target), { recursive: true });
      await writeFile(target, content);
    },
    read: (sandboxPath) => readFile(join(dir, sandboxPath)),
  };
}

let toolsModule;
async function tools() {
  if (!toolsModule) {
    const { default: extension } = await import(join(root, "packages/eve-office/dist/index.mjs"));
    extension({});
    toolsModule = await import(join(root, "packages/eve-office/dist/tools/index.mjs"));
  }
  return toolsModule;
}

/** Runs one eve-office tool on `input`, the way the agent runs it, and returns its output and bytes. */
async function runTool(tool, input) {
  const t = (await tools())[tool];
  const sandbox = await diskSandbox();
  try {
    const output = await t.execute(input, { getSandbox: async () => sandbox });
    const bytes = output.ok ? new Uint8Array(await sandbox.read(output.file.path)) : null;
    return { output, bytes };
  } finally {
    await rm(sandbox.dir, { recursive: true, force: true });
  }
}

let renderer;
async function render(bytes, type, locale) {
  if (!renderer) {
    const mod = await import(join(root, "packages/office-render/dist/index.js"));
    const found = mod.findOfficeTools();
    if (!found) throw new Error("LibreOffice (soffice) and Poppler (pdftoppm) are needed to render the previews");
    renderer = { renderToPngs: mod.renderToPngs, tools: found };
  }
  const dpi = DPI[type];
  if (type === "csv") {
    // LibreOffice prints a raw CSV with its own page header and footer, so the
    // preview is the same rows laid out as a plain sheet.
    bytes = await csvPreviewWorkbook(bytes);
    type = "xlsx";
  }
  const { pages } = await renderer.renderToPngs(bytes, type, { tools: renderer.tools, dpi, locale });
  return pages.slice(0, MAX_PAGES[type]);
}

/** RFC 4180 rows of a CSV file (BOM dropped, quotes resolved); every cell stays text. */
function parseCsv(text) {
  const rows = [];
  let row = [];
  let cell = "";
  let quoted = false;
  const s = text.replace(/^\uFEFF/, "");
  for (let i = 0; i < s.length; i++) {
    const c = s[i];
    if (quoted) {
      if (c === '"' && s[i + 1] === '"') (cell += '"'), i++;
      else if (c === '"') quoted = false;
      else cell += c;
    } else if (c === '"') quoted = true;
    else if (c === ",") row.push(cell), (cell = "");
    else if (c === "\n" || c === "\r") {
      if (c === "\r" && s[i + 1] === "\n") i++;
      row.push(cell), rows.push(row), (row = []), (cell = "");
    } else cell += c;
  }
  if (cell !== "" || row.length) row.push(cell), rows.push(row);
  return rows;
}

/** The CSV rows as a one-sheet workbook for the preview: header bold, cells exactly as written. */
async function csvPreviewWorkbook(bytes) {
  const { buildWorkbook } = await import(join(root, "packages/office-compile/dist/index.js"));
  const rows = parseCsv(new TextDecoder().decode(bytes));
  const letter = (i) => String.fromCharCode(65 + i);
  const width = rows[0].map((_, c) => Math.min(40, Math.max(...rows.map((r) => (r[c] ?? "").length)) + 2));
  const cells = rows.flatMap((r, y) =>
    r.map((v, x) => {
      const ref = `${letter(x)}${y + 1}`;
      if (y === 0) return { ref, value: v, style: { bold: true, fill: "E5EDF5", border: "bottom" } };
      // What a spreadsheet shows on open: numbers as numbers, ISO dates as dates, the rest as text.
      if (/^-?\d+(\.\d+)?$/.test(v)) return { ref, value: Number(v) };
      if (/^\d{4}-\d{2}-\d{2}$/.test(v)) return { ref, value: v, style: { numFmt: "yyyy-mm-dd" } };
      return { ref, value: v };
    }),
  );
  const result = await buildWorkbook(
    { locale: "en-US", sheets: [{ name: "CSV", columns: width.map((w, i) => ({ col: letter(i), width: w })), cells }] },
    { recalc: "never" },
  );
  if (!result.ok) throw new Error(`csv preview: ${result.feedback}`);
  return result.bytes;
}

/**
 * Frames the previews in place (tooling/preview-image.py): a sheet or page is
 * cropped to its content and scaled down; every picture gets a thin border
 * and a 256-colour palette.
 */
async function optimise(paths, type) {
  if (paths.length === 0) return;
  try {
    await run("python3", [join(root, "tooling/preview-image.py"), "frame", FRAME[type], String(MAX_WIDTH), ...paths], { cwd: tmpdir() });
  } catch (e) {
    throw new Error(`examples: python3 with Pillow is needed to frame the previews (pip install pillow)\n${e.stderr ?? e.message}`);
  }
}

const extOf = (type) => type;
const json = (value) => `${JSON.stringify(value, null, 2)}\n`;

/** Writes the file, spec, previews and metadata of one example. */
async function writeExample(meta, input, output, bytes) {
  const dir = join(filesDir, meta.slug);
  await rm(dir, { recursive: true, force: true });
  await mkdir(dir, { recursive: true });
  const file = `${meta.slug}.${extOf(meta.type)}`;
  await writeFile(join(dir, file), bytes);
  await writeFile(join(dir, "spec.json"), json(input));
  const locale = input.spec?.locale ?? input.spec?.lang ?? input.locale ?? "en-US";
  const pages = await render(bytes, meta.type, locale);
  const previews = [];
  for (const [i, png] of pages.entries()) {
    const name = `preview-${i + 1}.png`;
    await writeFile(join(dir, name), png);
    previews.push(name);
  }
  await optimise(previews.map((p) => join(dir, p)), meta.type);
  const record = {
    ...meta,
    file,
    previews,
    summary: output.summary,
    findings: output.findings ?? [],
  };
  await writeFile(join(dir, "example.json"), json(record));
  console.log(`${meta.slug}: ${file}, ${previews.length} preview(s)${record.findings.length ? `, ${record.findings.length} finding(s)` : ""}`);
}

async function buildDeterministic() {
  for (const ex of deterministicExamples) {
    const { spec, ...meta } = ex;
    const input = ex.type === "csv" ? { filename: ex.slug, ...spec } : { filename: ex.slug, spec };
    const { output, bytes } = await runTool(ex.tool, input);
    if (!output.ok) throw new Error(`${ex.slug}: the spec was rejected:\n${JSON.stringify(output, null, 2)}`);
    await writeExample({ ...meta, source: "spec" }, input, output, bytes);
  }
}

/** Model-made examples again from their committed spec.json, with the current engine. */
async function rebuildFromSpecs() {
  for (const ex of await readExamples()) {
    if (ex.source !== "model") continue;
    const { file: _file, previews: _previews, summary: _summary, findings: _findings, ...meta } = ex;
    const input = JSON.parse(await readFile(join(filesDir, ex.slug, "spec.json"), "utf8"));
    const { output, bytes } = await runTool(ex.tool, input);
    if (!output.ok) throw new Error(`${ex.slug}: the spec was rejected:\n${JSON.stringify(output, null, 2)}`);
    await writeExample(meta, input, output, bytes);
  }
}

/** The value of one variable in a .env file, without echoing anything. */
async function envValue(path, name) {
  const text = await readFile(path, "utf8");
  for (const line of text.split("\n")) {
    const m = new RegExp(`^\\s*(?:export\\s+)?${name}\\s*=\\s*(.*)\\s*$`).exec(line);
    if (m) return m[1].replace(/^(['"])(.*)\1$/, "$2");
  }
  return undefined;
}

async function buildLive() {
  let key = process.env.AI_GATEWAY_API_KEY;
  if (!key && process.env.EXAMPLES_ENV_FILE) key = await envValue(process.env.EXAMPLES_ENV_FILE, "AI_GATEWAY_API_KEY");
  if (!key) throw new Error("examples --live: set AI_GATEWAY_API_KEY or EXAMPLES_ENV_FILE");
  const model = process.env.EXAMPLES_MODEL;
  if (!model) throw new Error("examples --live: set EXAMPLES_MODEL to the gateway model id to run");
  const { NODE_ENV: _drop, ...parentEnv } = process.env;
  const date = new Date().toISOString().slice(0, 10);
  const eve = join(agentDir, "node_modules/.bin/eve");

  console.log(`examples: live run on ${model}`);
  const env = { ...parentEnv, AI_GATEWAY_API_KEY: key, FIXTURE_MODEL: model, EVE_TELEMETRY_DISABLED: "1" };
  let stdout;
  try {
    ({ stdout } = await run(eve, ["eval", "--json", "live/files"], { cwd: agentDir, env, maxBuffer: 512 * 1024 * 1024, timeout: 1_800_000 }));
  } catch (e) {
    // A failed eval still prints its JSON report; keep what the model made.
    stdout = e.stdout ?? "";
    if (!stdout.includes("\n{")) throw new Error(`eve eval failed on ${model} with no report`);
  }
  const report = JSON.parse(stdout.slice(stdout.indexOf("\n{") + 1));
  for (const brief of liveBriefs) {
    const result = report.results.find((r) => r.id === brief.id)?.result;
    const calls = (result?.derived?.toolCalls ?? []).filter((c) => c.name === `office__${brief.tool}`);
    const made = calls.filter((c) => c.output?.ok === true);
    const { slug } = brief;
    if (made.length === 0) {
      console.warn(`${slug}: ${model} made no file (${calls.length} call(s) of ${brief.tool})`);
      continue;
    }
    const call = made.at(-1);
    const { output, bytes } = await runTool(brief.tool, call.input);
    if (!output.ok) throw new Error(`${slug}: the recorded tool input no longer makes a file`);
    await writeExample(
      {
        slug,
        type: brief.type,
        title: brief.title,
        tool: brief.tool,
        brief: (await liveBrief(brief.id)) ?? brief.title,
        source: "model",
        date,
        attempts: calls.length,
        rejected: calls.length - made.length,
      },
      call.input,
      output,
      bytes,
    );
  }
}

/** The prompt of a live eval case, read from the eval file so it is never copied by hand. */
async function liveBrief(id) {
  const text = await readFile(join(agentDir, "evals/live/files.eval.ts"), "utf8");
  const prompts = [...text.matchAll(/prompt:\s*\n?\s*"((?:[^"\\]|\\.)*)"/g)].map((m) => JSON.parse(`"${m[1]}"`));
  return prompts[Number(id.split("/").pop())];
}

// ---------- READMEs ----------

function findingLines(findings) {
  return findings.map((f) => `- ${f.severity ? `${f.severity}: ` : ""}${f.path ? `\`${f.path}\` ` : ""}${f.message ?? JSON.stringify(f)}`);
}

function exampleReadme(ex) {
  const made =
    ex.source === "model"
      ? `Made by a model through the extension on ${ex.date}; ${ex.edited ? `one change to its spec: ${ex.edited}` : "unedited"}. The model got the brief below as its only user message (in the fixture agent, examples/fixture-agent) and called \`office__${ex.tool}\`${ex.attempts > 1 ? ` ${ex.attempts} times (${ex.rejected} call(s) rejected by the spec checks, then fixed by the model)` : " once"}. [spec.json](spec.json) is the tool input it sent; the file is that input run through the same tool again, because the eval sandbox is not kept.`
      : `Made from a hand-written spec ([tooling/example-specs.mjs](../../../tooling/example-specs.mjs)) with \`office__${ex.tool}\`. [spec.json](spec.json) is the tool input. CI re-runs it and checks the committed file still matches.`;
  const notes = exampleNotes[ex.slug] ?? [];
  const lines = [
    `# ${ex.title}`,
    "",
    `${TYPE_NAME[ex.type]}: [${ex.file}](${ex.file})`,
    "",
    made,
    "",
    "## Brief",
    "",
    `> ${ex.brief}`,
    "",
  ];
  if (ex.look?.length) lines.push("## What to look at", "", ...ex.look.map((l) => `- ${l}`), "");
  lines.push("## Tool result", "", ex.summary ?? "", "");
  if (ex.findings.length) lines.push("Findings the tool returned:", "", ...findingLines(ex.findings), "");
  if (notes.length) lines.push("## Known issues", "", ...notes.map((n) => `- ${n}`), "");
  const which =
    ex.type === "pptx" ? "every slide" : ex.type === "csv" ? "the rows as a spreadsheet shows them on open" : ex.previews.length < MAX_PAGES[ex.type] ? "every page" : `the first ${ex.previews.length} pages`;
  const framing = ex.type === "pptx" ? "" : ", cropped to the content";
  lines.push("## Preview", "", `Rendered with LibreOffice at ${DPI[ex.type]} dpi${framing}, ${which}. Excel, PowerPoint and Word may lay text out slightly differently.`, "");
  for (const p of ex.previews) lines.push(`![${ex.title}, ${p.replace(".png", "").replace("-", " ")}](${p})`, "");
  return lines.join("\n");
}

async function readExamples() {
  const out = [];
  for (const slug of (await readdir(filesDir)).sort()) {
    try {
      out.push(JSON.parse(await readFile(join(filesDir, slug, "example.json"), "utf8")));
    } catch {
      // not an example folder
    }
  }
  const order = { spec: 0, model: 1 };
  const typeOrder = ["xlsx", "pptx", "docx", "csv"];
  return out.sort((a, b) => order[a.source] - order[b.source] || typeOrder.indexOf(a.type) - typeOrder.indexOf(b.type) || a.slug.localeCompare(b.slug));
}

async function folderBytes(dir) {
  let total = 0;
  for (const name of await readdir(dir, { withFileTypes: true })) {
    const p = join(dir, name.name);
    total += name.isDirectory() ? await folderBytes(p) : (await stat(p)).size;
  }
  return total;
}

/** The preview the gallery shows: `cover` (1-based) when set, else the second slide of a deck, else the first page. */
const cover = (ex) => ex.previews[Math.min(ex.previews.length, ex.cover ?? (ex.type === "pptx" ? 2 : 1)) - 1];

function galleryReadme(examples) {
  const row = (ex) =>
    `| [<img src="${ex.slug}/${cover(ex)}" alt="${ex.title}" width="220">](${ex.slug}/README.md) | ${ex.type} | ${ex.title} | ${ex.source === "model" ? `a model, ${ex.date}` : "spec"} | [${ex.file}](${ex.slug}/${ex.file}) · [folder](${ex.slug}) |`;
  const table = (list) => ["| Preview | Type | Title | Made by | Files |", "|---|---|---|---|---|", ...list.map(row)];
  const spec = examples.filter((e) => e.source === "spec");
  const model = examples.filter((e) => e.source === "model");
  return [
    "# Example files",
    "",
    "Real Word, PowerPoint, Excel and CSV files made by the eve-office tools. Click a preview for the brief, the spec and every page; click the file name to download it.",
    "",
    "- **From a spec:** hand-written specs in [tooling/example-specs.mjs](../../tooling/example-specs.mjs). `pnpm build && pnpm examples` makes them again; CI checks that the committed files still match their specs.",
    "- **From a model:** a model got a short brief as its only user message and wrote the spec itself through the extension (`pnpm examples --live`, run locally). The specs are the model's (a folder README says when one was changed); `pnpm examples --respec` builds the files from them again with the current engine. The folder README notes any defect.",
    "",
    "Previews are LibreOffice renders. Office may show text and charts slightly differently.",
    "",
    "## From a spec",
    "",
    ...table(spec),
    "",
    ...(model.length ? ["## From a model", "", ...table(model), ""] : []),
  ].join("\n");
}

async function writeDocs() {
  const examples = await readExamples();
  for (const ex of examples) await writeFile(join(filesDir, ex.slug, "README.md"), exampleReadme(ex));
  await writeFile(join(filesDir, "README.md"), galleryReadme(examples));
  const size = await folderBytes(filesDir);
  console.log(`examples: ${examples.length} examples, gallery ${(size / 1024 / 1024).toFixed(2)} MB`);
}

await mkdir(filesDir, { recursive: true });
if (mode === "spec") await buildDeterministic();
if (mode === "live") await buildLive();
if (mode === "respec") await rebuildFromSpecs();
await writeDocs();

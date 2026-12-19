// Real Office round trip (dev only, macOS): every example spec and a set of
// fuzzed specs are compiled, and each .docx is opened in Microsoft Word and
// each .xlsx in Microsoft Excel through AppleScript, read only. A file Office
// refuses, wants to repair or convert, or that hangs past the time limit is a
// failure. A few facts are read back: Word's page count, Excel's sheet names,
// and every formula cell Excel recalculates against the value the file caches.
// PowerPoint is not installed here, so each .pptx is opened with LibreOffice
// instead (it must convert to one PDF page per slide); the schema and semantic
// checks (pnpm validate:ooxml) cover decks beyond that.
//
//   pnpm build && node tooling/office-open-check.mjs [--fuzz 20] [--seed 1] [--only docx,xlsx,pptx] [--keep]
//
// --keep leaves the copies in the sandbox temp folders for a look by hand.
//
// Care for the person's own session: files are copied into the app's own
// sandbox temp folder (no file access prompt), opened read only and closed by
// their unique name without saving. Documents already open are never touched.
// An app that was running before is never quit; an app this script started is
// quit at the end. Alerts are switched off during the run (so a damaged file
// fails the open instead of showing a dialog) and restored afterwards. Files
// run one at a time, each with a time limit. In CI, or off macOS, it skips.
// Exit code 1 when any file fails.

import { execFile } from "node:child_process";
import { existsSync } from "node:fs";
import { createRequire } from "node:module";
import { mkdir, rm, writeFile } from "node:fs/promises";
import { homedir, tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import { promisify } from "node:util";

const run = promisify(execFile);
const root = fileURLToPath(new URL("..", import.meta.url));

if (process.platform !== "darwin" || process.env.CI) {
  console.log("office-open-check: skipped (needs macOS with Microsoft Word and Excel, and not CI).");
  process.exit(0);
}

const args = process.argv.slice(2);
const opt = (name, fallback) => {
  const i = args.indexOf(`--${name}`);
  return i >= 0 && args[i + 1] ? args[i + 1] : fallback;
};
const fuzzCount = Number(opt("fuzz", "20"));
const seed = Number(opt("seed", String(Date.now() % 100000)));
const only = new Set(opt("only", "docx,xlsx,pptx").split(","));
const keep = args.includes("--keep");
const OPEN_TIMEOUT_S = 60;

const { buildDeck, buildDocument, buildWorkbook } = await import(`${root}packages/office-compile/dist/index.js`);
const { findOfficeTools, renderToPngs } = await import(`${root}packages/office-render/dist/index.js`);
const { exampleSpecs } = await import(`${root}tooling/ooxml-check/specs.ts`);
const fc = (await import("fast-check")).default;
const arb = await import(`${root}test-fixtures/arbitraries.ts`);
const JSZip = createRequire(`${root}tooling/ooxml-check/package.json`)("jszip");

const APPS = {
  docx: { name: "Microsoft Word", bundle: "/Applications/Microsoft Word.app", container: "com.microsoft.Word" },
  xlsx: { name: "Microsoft Excel", bundle: "/Applications/Microsoft Excel.app", container: "com.microsoft.Excel" },
};

async function osascript(script, timeoutS) {
  try {
    const { stdout } = await run("osascript", ["-e", script], { timeout: (timeoutS + 10) * 1000 });
    return { ok: true, out: stdout.trim() };
  } catch (error) {
    const e = /** @type {{ stderr?: string, killed?: boolean, signal?: string }} */ (error);
    return { ok: false, out: e.killed || e.signal ? `timed out after ${timeoutS} s` : (e.stderr ?? String(error)).trim() };
  }
}

const quote = (s) => `"${s.replace(/\\/g, "\\\\").replace(/"/g, '\\"')}"`;

async function isRunning(app) {
  const r = await osascript(`return application ${quote(app)} is running`, 10);
  return r.ok && r.out === "true";
}

// ---- the files ------------------------------------------------------------

/** @type {{ label: string, kind: "docx" | "xlsx" | "pptx", bytes: Uint8Array }[]} */
const files = [];
const ext = { workbook: "xlsx", deck: "pptx", document: "docx" };
const buildFailures = [];
async function build(format, spec, label) {
  try {
    if (format === "workbook") return await buildWorkbook(spec);
    if (format === "deck") return await buildDeck(spec, { render: "never" });
    return await buildDocument(spec);
  } catch (error) {
    // A throw is an engine defect too: keep the spec so it can be reproduced.
    const file = join(tmpdir(), `office-open-check-${label.replace(/\W+/g, "-")}.json`);
    await writeFile(file, JSON.stringify(spec));
    buildFailures.push(`${label}: build threw ${String(error).split("\n")[0].slice(0, 200)} (spec in ${file})`);
    return { ok: false, stage: "throw", feedback: String(error) };
  }
}
for (const s of exampleSpecs()) {
  if (!only.has(ext[s.format])) continue;
  const r = await build(s.format, s.spec, s.name);
  if ("bytes" in r) files.push({ label: s.name, kind: ext[s.format], bytes: r.bytes });
  else console.log(`${s.name}: spec rejected (${r.feedback.slice(0, 120)})`);
}
const fuzzed = { workbook: arb.workbookSpec, deck: arb.deckSpec(), document: arb.documentSpec() };
for (const [format, a] of Object.entries(fuzzed)) {
  if (!only.has(ext[format])) continue;
  let n = 0;
  // Draw until `fuzzCount` specs compile (the parser rejects some, by design).
  for (const spec of fc.sample(a, { numRuns: fuzzCount * 20, seed: seed + format.length })) {
    if (n >= fuzzCount) break;
    const r = await build(format, spec, `fuzz/${format}-${seed}-${n}`);
    if (r.stage === "throw") n++;
    if (!r.ok && !(format === "workbook" && r.stage === "formulas")) continue;
    files.push({ label: `fuzz/${format}-${seed}-${n++}`, kind: ext[format], bytes: r.bytes });
  }
}

// ---- Word and Excel -----------------------------------------------------------

/** Formula cells and their cached values, by sheet, from the file itself. */
async function cachedFormulas(bytes) {
  const zip = await JSZip.loadAsync(bytes);
  const wb = await zip.file("xl/workbook.xml").async("string");
  const rels = await zip.file("xl/_rels/workbook.xml.rels").async("string");
  const target = new Map([...rels.matchAll(/<Relationship\b[^>]*Id="([^"]+)"[^>]*Target="([^"]+)"/g)].map((m) => [m[1], m[2]]));
  const out = [];
  let index = 0;
  for (const m of wb.matchAll(/<sheet\b[^>]*\br:id="([^"]+)"/g)) {
    index++;
    const path = `xl/${target.get(m[1]).replace(/^\/?xl\//, "")}`;
    const xml = (await zip.file(path)?.async("string")) ?? "";
    for (const c of xml.matchAll(/<c\b([^>]*?)(?<!\/)>((?:(?!<\/c>)[\s\S])*)<\/c>/g)) {
      if (!/<f[\s>]/.test(c[2])) continue;
      const ref = /\br="([A-Z]+\d+)"/.exec(c[1])?.[1];
      const v = /<v>([^<]*)<\/v>/.exec(c[0])?.[1];
      const t = /\bt="(\w+)"/.exec(c[1])?.[1];
      if (ref && v !== undefined && t !== "e" && out.length < 200) out.push({ sheet: index, ref, type: t ?? "n", cached: t === "str" || t === "s" ? v : Number(v) });
    }
  }
  return out;
}

async function checkInWord(path, name) {
  const r = await osascript(
    `with timeout of ${OPEN_TIMEOUT_S} seconds
tell application "Microsoft Word"
  open file name (POSIX file ${quote(path)} as text) with read only without confirm conversions and add to recent files
  set d to document ${quote(name)}
  set p to compute statistics d statistic statistic pages
  set n to count of paragraphs of d
  close d saving no
  return (p as text) & "|" & (n as text)
end tell
end timeout`,
    OPEN_TIMEOUT_S,
  );
  if (!r.ok) return { ok: false, detail: r.out };
  const [pages, paragraphs] = r.out.split("|").map(Number);
  return { ok: pages > 0, detail: `${pages} page(s), ${paragraphs} paragraphs` };
}

async function checkInExcel(path, bytes) {
  const formulas = await cachedFormulas(bytes);
  // General format first (in memory only, the copy is closed without saving), so a date-formatted
  // result reads as its serial number and a number in full, not as locale display text.
  const reads = formulas
    .map((f) => `set number format of range ${quote(f.ref)} of worksheet ${f.sheet} of wb to "General"\n  set end of vals to (value of range ${quote(f.ref)} of worksheet ${f.sheet} of wb) as text`)
    .join("\n  ");
  const r = await osascript(
    `with timeout of ${OPEN_TIMEOUT_S} seconds
tell application "Microsoft Excel"
  set wb to open workbook workbook file name (POSIX file ${quote(path)} as text) read only true add to mru false
  set names to name of every worksheet of wb
  calculate full
  set vals to {}
  ${reads}
  close wb saving no
  set AppleScript's text item delimiters to (ASCII character 30)
  return (names as text) & (ASCII character 29) & (vals as text)
end tell
end timeout`,
    OPEN_TIMEOUT_S,
  );
  if (!r.ok) return { ok: false, detail: r.out };
  const [sheetText, valText] = r.out.split("\u001d");
  const sheets = sheetText.split("\u001e");
  const values = formulas.length ? valText.split("\u001e") : [];
  const mismatches = [];
  formulas.forEach((f, i) => {
    const got = values[i];
    // AppleScript writes numbers with the system's decimal mark and booleans as words.
    const num = Number(String(got).replace(",", "."));
    const same =
      f.type === "b" ? (got === "true") === (f.cached === 1) : typeof f.cached === "number" ? Math.abs(num - f.cached) <= 1e-9 * Math.max(1, Math.abs(f.cached)) : got === f.cached;
    if (!same) mismatches.push(`${f.sheet}!${f.ref} cached ${f.cached}, Excel ${got}`);
  });
  return {
    ok: mismatches.length === 0,
    detail: `sheets ${JSON.stringify(sheets)}, ${formulas.length} formula(s) recalculated${mismatches.length ? `; ${mismatches.length} differ: ${mismatches.slice(0, 3).join("; ")}` : ", all match"}`,
  };
}

const results = [];
for (const kind of ["docx", "xlsx"]) {
  const list = files.filter((f) => f.kind === kind);
  if (!list.length) continue;
  const app = APPS[kind];
  if (!existsSync(app.bundle)) {
    console.log(`${app.name} is not installed; skipping ${list.length} .${kind} file(s).`);
    continue;
  }
  const wasRunning = await isRunning(app.name);
  const alertsBefore = await osascript(`tell application ${quote(app.name)} to get display alerts`, 30);
  await osascript(`tell application ${quote(app.name)} to set display alerts to ${kind === "docx" ? "alerts none" : "false"}`, 30);
  const dir = join(homedir(), "Library/Containers", app.container, "Data/tmp", `office-open-check-${process.pid}`);
  await mkdir(dir, { recursive: true });
  try {
    let i = 0;
    for (const f of list) {
      const name = `ooc-${process.pid}-${i++}.${kind}`;
      const path = join(dir, name);
      await writeFile(path, f.bytes);
      const t0 = Date.now();
      const res = kind === "docx" ? await checkInWord(path, name) : await checkInExcel(path, f.bytes);
      results.push({ label: f.label, kind, app: app.name, ...res, ms: Date.now() - t0 });
      console.log(`${res.ok ? "ok  " : "FAIL"} ${kind} ${f.label}: ${res.detail} (${Date.now() - t0} ms)`);
      if (!res.ok && /timed out/.test(res.detail)) {
        console.log(`${app.name} did not answer in ${OPEN_TIMEOUT_S} s; it may be showing a dialog. Stopping the ${kind} run so nothing else queues behind it.`);
        break;
      }
    }
  } finally {
    if (alertsBefore.ok && alertsBefore.out) {
      const value = kind === "docx" ? alertsBefore.out.replace(/^alerts /, "alerts ") : alertsBefore.out;
      await osascript(`tell application ${quote(app.name)} to set display alerts to ${value}`, 30);
    }
    if (!wasRunning) await osascript(`tell application ${quote(app.name)} to quit saving no`, 30);
    if (!keep) await rm(dir, { recursive: true, force: true });
  }
}

// ---- decks: LibreOffice ---------------------------------------------------------

const decks = files.filter((f) => f.kind === "pptx");
if (decks.length) {
  const tools = findOfficeTools();
  if (!tools) console.log(`LibreOffice and Poppler are not installed; skipping ${decks.length} .pptx file(s).`);
  for (const f of tools ? decks : []) {
    const t0 = Date.now();
    const slides = ((await (await JSZip.loadAsync(f.bytes)).file("ppt/presentation.xml").async("string")).match(/<p:sldId\b/g) ?? []).length;
    let res;
    try {
      const out = await renderToPngs(f.bytes, "pptx", { tools, dpi: 20, timeoutMs: 120_000 });
      res = { ok: out.pages.length === slides, detail: `${out.pages.length} page(s) for ${slides} slide(s)` };
    } catch (error) {
      res = { ok: false, detail: String(error).slice(0, 300) };
    }
    results.push({ label: f.label, kind: "pptx", app: "LibreOffice", ...res, ms: Date.now() - t0 });
    console.log(`${res.ok ? "ok  " : "FAIL"} pptx ${f.label}: ${res.detail} (${Date.now() - t0} ms)`);
  }
}

// ---- summary ----------------------------------------------------------------------

const summary = {};
for (const r of results) {
  const k = `${r.kind} in ${r.app}`;
  summary[k] ??= { opened: 0, failed: 0 };
  summary[k][r.ok ? "opened" : "failed"]++;
}
for (const f of buildFailures) console.log(`FAIL build ${f}`);
console.log(`\nseed ${seed}, ${fuzzCount} fuzzed spec(s) per format`);
for (const [k, v] of Object.entries(summary)) console.log(`${k}: ${v.opened} passed, ${v.failed} failed`);
if (buildFailures.length) console.log(`builds that threw: ${buildFailures.length}`);
if (results.some((r) => !r.ok) || buildFailures.length) process.exitCode = 1;

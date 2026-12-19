// pnpm validate:ooxml: every example spec compiled and checked against the
// ECMA-376 Transitional schemas and the semantic package rules.
//
//   node tooling/ooxml-check/run.ts [--tests] [--no-xsd] [file-or-folder ...]
//
// Without arguments it compiles every example spec (specs.ts) and checks the
// committed README samples. --tests also runs the compiler and extension test
// suites with OOXML_DUMP_DIR set, so every Office file a test writes is
// checked too. Extra paths are checked as they are.
//
// The schemas are downloaded on first use into a cache (see schemas.ts);
// --no-xsd runs the semantic checks only. xmllint (libxml2) must be on PATH
// for the schema checks.
// Exit code 1 when any file has an error, 2 when a tool or the schemas are missing.

import { execFileSync } from "node:child_process";
import { existsSync, statSync } from "node:fs";
import { mkdtemp, readdir, readFile, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";

import { buildDeck, buildDocument, buildWorkbook } from "@vatsonai/office-compile";

import { ensureSchemas, schemaNamespaces } from "./schemas.ts";
import { exampleSpecs } from "./specs.ts";
import { checkFiles, kindOf, type FileIssue } from "./validate.ts";
import { hasXmllint } from "./xsd.ts";

const root = fileURLToPath(new URL("../..", import.meta.url));
const args = process.argv.slice(2);
const withTests = args.includes("--tests");
const noXsd = args.includes("--no-xsd");
const paths = args.filter((a) => !a.startsWith("--"));

async function filesIn(path: string): Promise<string[]> {
  if (!statSync(path).isDirectory()) return kindOf(path) ? [path] : [];
  const out: string[] = [];
  for (const name of await readdir(path, { recursive: true })) {
    const full = join(path, String(name));
    if (kindOf(full) && statSync(full).isFile()) out.push(full);
  }
  return out.sort();
}

let schemaDir: string | null = null;
let known = new Set<string>();
if (!noXsd) {
  if (!(await hasXmllint())) {
    console.error("xmllint (libxml2) is not on PATH; install it (apt-get install libxml2-utils) or pass --no-xsd.");
    process.exit(2);
  }
  try {
    schemaDir = await ensureSchemas();
  } catch (error) {
    console.error(`The ECMA-376 schemas could not be fetched: ${(error as Error).message}`);
    process.exit(2);
  }
  known = await schemaNamespaces(schemaDir);
}

const files: { label: string; bytes: Uint8Array }[] = [];

const t0 = Date.now();
let specCount = 0;
if (!paths.length) {
  for (const s of exampleSpecs()) {
    specCount++;
    const r =
      s.format === "workbook"
        ? await buildWorkbook(s.spec)
        : s.format === "deck"
          ? await buildDeck(s.spec, { render: "never" })
          : await buildDocument(s.spec);
    const ext = s.format === "workbook" ? "xlsx" : s.format === "deck" ? "pptx" : "docx";
    if (!("bytes" in r)) {
      console.error(`${s.name}: the spec was rejected: ${r.feedback.slice(0, 300)}`);
      process.exitCode = 1;
      continue;
    }
    files.push({ label: `${s.name}.${ext}`, bytes: r.bytes });
  }
  const samples = join(root, "docs/assets/samples/files");
  if (existsSync(samples)) for (const f of await filesIn(samples)) files.push({ label: f.slice(root.length), bytes: await readFile(f) });
}
for (const p of paths) for (const f of await filesIn(p)) files.push({ label: f, bytes: await readFile(f) });

let dump: string | null = null;
if (withTests) {
  dump = await mkdtemp(join(tmpdir(), "ooxml-tests-"));
  for (const pkg of ["@vatsonai/office-compile", "@vatsonai/eve-office", "office-ooxml-check"]) {
    console.log(`Running the ${pkg} tests with OOXML_DUMP_DIR ...`);
    execFileSync("pnpm", ["--filter", pkg, "exec", "vitest", "run", "--reporter=dot"], { cwd: root, stdio: ["ignore", "ignore", "inherit"], env: { ...process.env, OOXML_DUMP_DIR: dump } });
  }
  for (const f of await filesIn(dump)) files.push({ label: `test-output/${f.slice(dump.length + 1)}`, bytes: await readFile(f) });
}

const result = await checkFiles(files, { schemaDir, known });
if (dump) await rm(dump, { recursive: true, force: true });

const errors = result.issues.filter((i) => i.severity === "error");
const byFile = new Map<string, FileIssue[]>();
for (const i of result.issues) byFile.set(i.file, [...(byFile.get(i.file) ?? []), i]);
for (const [file, list] of byFile) {
  console.log(`\n${file}`);
  for (const i of list.slice(0, 20)) console.log(`  ${i.severity} ${i.source}/${i.code}${i.part ? ` ${i.part}` : ""}: ${i.detail}`);
  if (list.length > 20) console.log(`  ... ${list.length - 20} more`);
}
console.log(
  `\n${result.files} files (${specCount} example specs${withTests ? ", test outputs" : ""}), ${result.parts} XML parts, ` +
    `${schemaDir ? "ECMA-376 Transitional schemas + " : ""}semantic checks: ${errors.length} errors, ${result.issues.length - errors.length} warnings, ${Date.now() - t0} ms`,
);
if (errors.length) process.exitCode = 1;

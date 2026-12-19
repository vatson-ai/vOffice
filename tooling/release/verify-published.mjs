// Checks a published version the way a user gets it: waits until npm shows all
// ten packages, installs them in an empty project, audits them, and makes one
// workbook, one deck and one document and reads each back.
// Usage: node tooling/release/verify-published.mjs 0.3.3

import { execFileSync } from "node:child_process";
import { mkdtempSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";

import { parseVersion } from "./lib.mjs";
import { readPackages } from "./workspace.mjs";

const version = process.argv[2] ?? "";
if (!parseVersion(version) || version.startsWith("v")) throw new Error("usage: node tooling/release/verify-published.mjs 0.3.3");
const names = readPackages().map((p) => p.name);

// npm install reads this short index. It can be minutes behind the page of a single version.
const isLive = async (name) => {
  const res = await fetch(`https://registry.npmjs.org/${encodeURIComponent(name)}`, { cache: "no-store", headers: { accept: "application/vnd.npm.install-v1+json" } });
  return res.ok && version in (await res.json()).versions;
};
const deadline = Date.now() + 20 * 60_000;
for (;;) {
  const live = await Promise.all(names.map((n) => isLive(n).catch(() => false)));
  const missing = names.filter((_, i) => !live[i]);
  if (missing.length === 0) break;
  if (Date.now() > deadline) throw new Error(`not on npm after 20 minutes: ${missing.join(", ")}`);
  console.log(`waiting for ${missing.length} package(s)`);
  await new Promise((r) => setTimeout(r, 15_000));
}

const app = mkdtempSync(join(tmpdir(), "office-published-"));
const run = (cmd, args) => execFileSync(cmd, args, { cwd: app, stdio: "inherit" });
writeFileSync(join(app, "package.json"), JSON.stringify({ name: "published-check", private: true, type: "module" }));
// Servers of the registry can disagree for a while, so the install gets a few tries.
for (let attempt = 1; ; attempt++) {
  try {
    run("npm", ["install", "--prefer-online", "--no-audit", "--no-fund", "--loglevel=error", ...names.map((n) => `${n}@${version}`)]);
    break;
  } catch (error) {
    if (attempt === 5) throw error;
    console.log(`install failed, try ${attempt + 1} of 5 in a minute`);
    await new Promise((r) => setTimeout(r, 60_000));
  }
}
run("npm", ["audit", "--omit=dev", "--audit-level=high"]);
writeFileSync(
  join(app, "check.mjs"),
  `
import { buildDeck, buildDocument, buildWorkbook } from "@vatsonai/office-compile";
import { readText } from "@vatsonai/office-read";
import { EXAMPLE_DECK_SPEC, EXAMPLE_DOCUMENT_SPEC, EXAMPLE_WORKBOOK_SPEC } from "@vatsonai/office-spec";

const made = {
  xlsx: await buildWorkbook(EXAMPLE_WORKBOOK_SPEC, { recalc: "never" }),
  pptx: await buildDeck(EXAMPLE_DECK_SPEC),
  docx: await buildDocument(EXAMPLE_DOCUMENT_SPEC),
};
for (const [type, result] of Object.entries(made)) {
  if (!result.ok) throw new Error(type + " rejected: " + result.feedback);
  const { text } = await readText(result.bytes);
  if (!text || text.length < 50) throw new Error(type + " reads back empty");
  console.log(type + ": " + result.bytes.length + " bytes, " + text.length + " characters read back");
}
`,
);
run("node", ["check.mjs"]);
console.log(`${version} installs and works`);

import assert from "node:assert/strict";
import { mkdir, readFile, writeFile } from "node:fs/promises";
import { join } from "node:path";
import { buildDocument } from "../../packages/office-compile/dist/index.js";
import { comparePackages } from "../../packages/office-edit/dist/index.js";
import { readText } from "../../packages/office-read/dist/index.js";
import { hostRunner } from "../../packages/office-render/dist/index.js";
import { previewResultText, runEditDocument, runPreviewFile } from "../../packages/office-tools/dist/index.js";

const [out] = process.argv.slice(2);
assert(out, "Usage: node scripts/office-quality-relay/build-word-page-repair.mjs <output-directory>");
await mkdir(out, { recursive: true });

const seeded = await buildDocument({
  title: "Workshop inspection handover",
  footer: "Workshop operations",
  pageNumbers: "page",
  blocks: [
    { kind: "heading", level: 1, text: "Close the inspection" },
    { kind: "list", style: "number", items: ["Record the condition of each asset.", "Give any open work to the incoming supervisor."] },
    { kind: "table", columns: ["Record", "Owner"], rows: [["Inspection register", "Workshop technician"], ["Open work", "Incoming supervisor"]] },
    { kind: "pageBreak" },
    { kind: "heading", level: 1, text: "File the record" },
    { kind: "paragraph", text: "File the signed register in the workshop office." },
  ],
});
assert(seeded.ok, seeded.feedback);
const original = join(out, "seeded.docx");
await writeFile(original, seeded.bytes);
const host = {
  read: (path) => readFile(path),
  save: async (name, bytes) => {
    const path = join(out, name);
    await writeFile(path, bytes);
    return path;
  },
  localRunner: hostRunner(),
};

const preview = (path) => runPreviewFile({ path, images: true }, host, { imageWidth: 1275 });
const before = await preview(original);
assert(before.ok && before.level === 2, JSON.stringify(before));
assert.equal(before.count, 2);
assert(before.findings.some((f) => f.id === "lonely-last-page" && f.location === "page 2"));
assert.equal(before.pageBreakCandidates?.paragraphs.length, 1);
const plan = { ops: [{ op: "remove_page_break", paragraph: before.pageBreakCandidates.paragraphs[0] }] };
const edited = await runEditDocument({ path: original, filename: "repaired.docx", plan }, host);
assert(edited.ok && edited.path, JSON.stringify(edited));
const after = await preview(edited.path);
assert(after.ok && after.level === 2, JSON.stringify(after));
assert.equal(after.count, 1);
assert(!after.findings.some((f) => f.id === "lonely-last-page" || f.id === "near-empty"));
assert.equal(after.pageBreakCandidates, undefined);
const repaired = await readFile(edited.path);
assert.deepEqual(await readFile(original), Buffer.from(seeded.bytes));
const comparison = comparePackages(seeded.bytes, repaired);
assert.deepEqual(comparison.changed, ["word/document.xml"]);
assert.deepEqual(comparison.recompressed, []);
assert.deepEqual(comparison.added, []);
assert.deepEqual(comparison.removed, []);
const extractText = async (bytes) => (await readText(bytes, { kind: "docx" })).text;
assert.equal(await extractText(seeded.bytes), await extractText(repaired));

for (const [name, result] of [["seeded", before], ["repaired", after]]) {
  assert.deepEqual(result.images.map((image) => image.page), Array.from({ length: result.count }, (_, i) => i + 1));
  for (const image of result.images) await writeFile(join(out, `${name}-${image.page}.png`), Buffer.from(image.base64, "base64"));
  console.log(previewResultText(result));
}
console.log(JSON.stringify({ plan, parts: edited.parts }, null, 2));

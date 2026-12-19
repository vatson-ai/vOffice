import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { mkdir, readFile, writeFile } from "node:fs/promises";
import { dirname, join, resolve } from "node:path";
import { buildDeck } from "../../packages/office-compile/dist/index.js";
import { comparePackages } from "../../packages/office-edit/dist/index.js";
import { readText } from "../../packages/office-read/dist/index.js";
import { hostRunner } from "../../packages/office-render/dist/index.js";
import { previewResultText, runEditDeck, runPreviewFile } from "../../packages/office-tools/dist/index.js";

const [destination] = process.argv.slice(2);
assert(destination, "Usage: node scripts/office-quality-relay/build-deck-text-box-repair.mjs <output-directory>");
const out = resolve(destination);
await mkdir(out, { recursive: true });

const takeaway = "June inspections reached 20";
const built = await buildDeck({
  title: "Workshop inspections",
  slides: [
    { kind: "title", title: "Workshop inspections", subtitle: "April to June" },
    { kind: "chart", title: "Inspections by month", takeaway, chart: { type: "column", categories: ["April", "May", "June"], series: [{ name: "Inspections", values: [12, 16, 20] }] } },
    { kind: "table", title: "Inspection records", columns: ["Record", "Owner"], rows: [["Inspection register", "Workshop technician"], ["Open work", "Incoming supervisor"]] },
  ],
}, { render: "never" });
assert(built.ok, built.feedback);

const original = join(out, "seeded.pptx");
const part = "ppt/slides/slide2.xml";
await writeFile(original, built.bytes);
const slideXml = (filename) => execFileSync("unzip", ["-p", filename, part], { encoding: "utf8" });
const beforeSeed = slideXml(original);
const shape = [...beforeSeed.matchAll(/<p:sp>[\s\S]*?<\/p:sp>/g)].map((match) => match[0]).find((xml) => xml.includes(`<a:t>${takeaway}</a:t>`));
assert(shape);
const offset = /<a:off x="(\d+)" y="(\d+)"\/>/.exec(shape);
assert(offset);
const clippedShape = shape.replace(offset[0], `<a:off x="-1300000" y="${offset[2]}"/>`);
const seededXml = beforeSeed.replace(shape, clippedShape);
await mkdir(join(out, "seed-parts", dirname(part)), { recursive: true });
await writeFile(join(out, "seed-parts", part), seededXml);
execFileSync("zip", ["-q", original, part], { cwd: join(out, "seed-parts") });
const seeded = await readFile(original);

const host = {
  read: (path) => readFile(path),
  save: async (name, bytes) => {
    const path = join(out, name);
    await writeFile(path, bytes);
    return path;
  },
  localRunner: hostRunner(),
};

const preview = (path) => runPreviewFile({ path, images: true }, host, { imageWidth: 1400, maxImageBytes: 4_000_000 });
const before = await preview(original);
assert(before.ok && before.level === 2, before.ok ? before.levelNote : before.error);
assert(before.findings.some((f) => f.id === "off-slide" && f.location === "slide 2" && f.level === 1));
assert.equal(before.textBoxCandidates?.candidates.length, 1);
const [candidate] = before.textBoxCandidates.candidates;
assert.equal(candidate.slide, 2);
assert(candidate.text.includes(takeaway));
const plan = { ops: [{ op: "fit_text_box", slide: candidate.slide, shapeId: candidate.shapeId }] };
const edited = await runEditDeck({ path: original, filename: "repaired.pptx", plan }, host);
assert(edited.ok && edited.path, JSON.stringify(edited));
const after = await preview(edited.path);
assert(after.ok && after.level === 2, after.ok ? after.levelNote : after.error);
assert(!after.findings.some((f) => f.id === "off-slide"));
assert.deepEqual(after.findings.filter((f) => f.severity !== "info"), []);
assert.equal(after.textBoxCandidates, undefined);
const repaired = await readFile(edited.path);
assert.deepEqual(await readFile(original), seeded);
const comparison = comparePackages(seeded, repaired);
assert.deepEqual(comparison.changed, [part]);
assert.deepEqual(comparison.recompressed, []);
assert.deepEqual(comparison.added, []);
assert.deepEqual(comparison.removed, []);
assert.equal(slideXml(edited.path), beforeSeed);
assert(comparison.identical.some((name) => /^ppt\/charts\/chart\d+\.xml$/.test(name)));
assert(comparison.identical.some((name) => /^ppt\/embeddings\/.+\.xlsx$/.test(name)));
assert(comparison.identical.includes("ppt/slides/slide3.xml"));
const extract = async (bytes) => (await readText(bytes, { kind: "pptx" })).text;
assert.equal(await extract(seeded), await extract(repaired));

for (const [name, result] of [["seeded", before], ["repaired", after]]) {
  assert.equal(result.count, 3);
  assert.deepEqual(result.images.map((image) => image.page), [1, 2, 3]);
  for (const image of result.images) await writeFile(join(out, `${name}-${image.page}.png`), Buffer.from(image.base64, "base64"));
  console.log(previewResultText(result));
}
for (const index of [0, 2]) assert.equal(before.images[index].base64, after.images[index].base64);
assert.notEqual(before.images[1].base64, after.images[1].base64);
console.log(JSON.stringify({ plan, parts: edited.parts, identical: comparison.identical.length }, null, 2));

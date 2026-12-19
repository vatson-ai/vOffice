import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { mkdir, readFile, writeFile } from "node:fs/promises";
import { dirname, join, resolve } from "node:path";
import { buildDeck } from "../../packages/office-compile/dist/index.js";
import { hostRunner } from "../../packages/office-render/dist/index.js";
import { previewResultText, runPreviewFile } from "../../packages/office-tools/dist/index.js";

const [destination] = process.argv.slice(2);
assert(destination, "Usage: node scripts/office-quality-relay/check-preview-image-coverage.mjs <output-directory>");
const out = resolve(destination);
await mkdir(out, { recursive: true });

const months = ["April", "May", "June"];
const counts = [12, 16, 20];
const takeaway = "June inspections reached 20";
const built = await buildDeck({
  title: "Workshop inspections",
  slides: [
    { kind: "title", title: "Workshop inspections", subtitle: "April to June" },
    { kind: "section", title: "Monthly records", subtitle: "Inspection counts and register handover" },
    ...months.map((title, i) => ({ kind: "stat", title, stats: [{ value: String(counts[i]), caption: "Completed inspections" }] })),
    { kind: "table", title: "Inspection register", columns: ["Record", "Owner"], rows: [["Completed inspections", "Workshop technician"], ["Open work", "Incoming supervisor"]] },
    { kind: "section", title: "Quarterly totals", subtitle: "Three months of completed inspections" },
    { kind: "stat", title: "April to June", stats: [{ value: String(counts.reduce((sum, count) => sum + count, 0)), caption: "Completed inspections across the quarter" }] },
    { kind: "chart", title: "Inspections by month", takeaway, chart: { type: "column", categories: months, series: [{ name: "Inspections", values: counts }] } },
  ],
}, { render: "never" });
assert(built.ok, built.feedback);

const seededPath = join(out, "seeded.pptx");
const part = "ppt/slides/slide9.xml";
await writeFile(seededPath, built.bytes);
const xml = execFileSync("unzip", ["-p", seededPath, part], { encoding: "utf8" });
const shape = [...xml.matchAll(/<p:sp>[\s\S]*?<\/p:sp>/g)].map((match) => match[0]).find((value) => value.includes(`<a:t>${takeaway}</a:t>`));
assert(shape);
const clipped = shape.replace(/<a:off x="\d+"/, '<a:off x="-1300000"');
assert.notEqual(shape, clipped);
const temp = join(out, "seed-parts");
await mkdir(join(temp, dirname(part)), { recursive: true });
const seededXml = xml.replace(shape, clipped);
await writeFile(join(temp, part), seededXml);
execFileSync("zip", ["-q", seededPath, part], { cwd: temp });

const runner = { read: (path) => readFile(path), localRunner: hostRunner() };
const preview = (path, pages, limits) => runPreviewFile({ path, images: true, pages }, runner, limits);
const first = await preview(seededPath);
assert(first.ok && first.level === 2, first.ok ? first.levelNote : first.error);
assert.deepEqual(first.imageCoverage, { unit: "slide", total: 9, basis: "libreoffice", omitted: 3, nextPages: "7-9" });
assert.deepEqual(first.images.map(({ page }) => page), [1, 2, 3, 4, 5, 6]);
assert.match(previewResultText(first), /ERROR \[off-slide\] \(file estimate\) slide 9/);
const second = await preview(seededPath, first.imageCoverage.nextPages);
assert(second.ok && second.level === 2);
assert.deepEqual(second.images.map(({ page }) => page), [7, 8, 9]);
assert.deepEqual(second.imageCoverage, { unit: "slide", total: 9, basis: "libreoffice", omitted: 6 });
assert.deepEqual(second.findings, first.findings);

for (const result of [first, second]) {
  console.log(previewResultText(result));
  for (const { page, base64 } of result.images) await writeFile(join(out, `seeded-${page}.png`), Buffer.from(base64, "base64"));
}

const hiddenPath = join(out, "hidden.pptx");
await writeFile(hiddenPath, await readFile(seededPath));
const firstPart = "ppt/slides/slide1.xml";
const firstXml = execFileSync("unzip", ["-p", seededPath, firstPart], { encoding: "utf8" });
await writeFile(join(temp, firstPart), firstXml.replace("<p:sld ", '<p:sld show="0" '));
execFileSync("zip", ["-q", hiddenPath, firstPart], { cwd: temp });
const hidden = await preview(hiddenPath, undefined, { maxImages: 8 });
assert(hidden.ok && hidden.level === 2);
assert.deepEqual(hidden.imageCoverage, { unit: "page", total: 8, basis: "libreoffice", omitted: 0 });
assert.deepEqual(hidden.images.map(({ page }) => page), [1, 2, 3, 4, 5, 6, 7, 8]);
assert.deepEqual(hidden.images.map(({ base64 }) => base64), [...first.images, ...second.images].slice(1).map(({ base64 }) => base64));
assert(hidden.findings.every(({ level }) => level === 1));
assert.match(previewResultText(hidden), /ERROR \[off-slide\] \(file estimate\) slide 9/);
console.log(previewResultText(hidden));

const word = resolve("docs/assets/office-quality-relay/word-page-repair/seeded.docx");
const wordFirst = await preview(word, undefined, { maxImages: 1 });
assert(wordFirst.ok && wordFirst.level === 2);
assert.deepEqual(wordFirst.imageCoverage, { unit: "page", total: 2, basis: "libreoffice", omitted: 1, nextPages: "2" });
const wordSecond = await preview(word, wordFirst.imageCoverage.nextPages, { maxImages: 1 });
assert(wordSecond.ok && wordSecond.images[0]?.page === 2);
for (const result of [wordFirst, wordSecond]) {
  console.log(previewResultText(result));
  for (const { page, base64 } of result.images) await writeFile(join(out, `word-${page}.png`), Buffer.from(base64, "base64"));
}

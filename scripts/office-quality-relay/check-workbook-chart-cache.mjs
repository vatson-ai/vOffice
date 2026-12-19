import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { copyFile, mkdir, readFile, writeFile } from "node:fs/promises";
import { dirname, join, resolve } from "node:path";
import { hostRunner } from "../../packages/office-render/dist/index.js";
import { previewResultText, runPreviewFile } from "../../packages/office-tools/dist/index.js";

const [destination] = process.argv.slice(2);
assert(destination, "Usage: node scripts/office-quality-relay/check-workbook-chart-cache.mjs <output-directory>");
const out = resolve(destination);
const baseline = resolve("docs/assets/office-quality-relay/public-0.3.0/cash-plan.xlsx");
const independent = resolve("docs/assets/office-quality-relay/independent/cash-plan.xlsx");
const seeded = join(out, "seeded.xlsx");
const part = "xl/charts/chart1.xml";
const seedParts = join(out, "seed-parts");
const entry = (file, name) => execFileSync("unzip", ["-p", file, name.replaceAll("[", "\\[")]);
const entries = (file) => execFileSync("unzip", ["-Z", "-1", file], { encoding: "utf8" }).trim().split("\n").sort();

await mkdir(join(seedParts, dirname(part)), { recursive: true });
const xml = entry(baseline, part).toString();
const original = /<c:numCache>[\s\S]*?<\/c:numCache>/.exec(xml)?.[0];
assert(original?.includes('<c:pt idx="5"><c:v>127847.128907776</c:v></c:pt>'));
const changed = original.replace(/<c:pt idx="4">[\s\S]*?<\/c:pt>/, "").replace("127847.128907776", "24000");
assert(!changed.includes('<c:pt idx="4">'));
await copyFile(baseline, seeded);
await writeFile(join(seedParts, part), xml.replace(original, changed));
execFileSync("zip", ["-q", seeded, part], { cwd: seedParts });
assert.deepEqual(entries(seeded), entries(baseline));
const changedParts = entries(seeded).filter((name) => !name.endsWith("/") && !entry(seeded, name).equals(entry(baseline, name)));
assert.deepEqual(changedParts, [part]);
console.log("Changed ZIP parts:", changedParts.join(", "));

const read = (path) => readFile(path);
const runner = { read, localRunner: hostRunner() };
const limits = { imageWidth: 1400, maxImages: 12, maxImageBytes: 6_000_000 };
const cacheFindings = (result) => result.findings.filter(({ id }) => id === "chart-cache-mismatch");
for (const [label, path] of [["baseline", baseline], ["seeded", seeded]]) {
  for (const [view, host, level] of [["sheet", { read }, 1.5], ["print", runner, 2]]) {
    const result = await runPreviewFile({ path, images: true }, host, limits);
    assert(result.ok && result.level === level, result.ok ? result.levelNote : result.error);
    assert.deepEqual(result.images.map(({ page }) => page), [1]);
    const findings = cacheFindings(result);
    assert.equal(findings.length, Number(label === "seeded"));
    if (findings.length) {
      assert.match(findings[0].message, /1 stale and 1 missing.*F12 has 109622\.2393344, chart cache has no point/);
      assert.match(previewResultText(result), /WARN \[chart-cache-mismatch\] \(saved file values\)/);
    }
    console.log(previewResultText(result));
    for (const { page, base64 } of result.images) await writeFile(join(out, `${label}-${view}-${page}.png`), Buffer.from(base64, "base64"));
  }
}

const reference = await runPreviewFile({ path: independent }, { read });
assert(reference.ok && reference.outline.some((line) => /chart "Closing cash by month"/.test(line)));
assert(reference.outline.some((line) => /34 formulas/.test(line)));
assert.deepEqual(cacheFindings(reference), []);
assert.deepEqual(await readFile(join(out, "baseline-print-1.png")), await readFile(join(out, "seeded-print-1.png")));
assert.notDeepEqual(await readFile(join(out, "baseline-sheet-1.png")), await readFile(join(out, "seeded-sheet-1.png")));

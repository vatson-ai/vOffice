import assert from "node:assert/strict";
import { mkdir, readFile, writeFile } from "node:fs/promises";
import { join, resolve } from "node:path";
import { hostRunner } from "../../packages/office-render/dist/index.js";
import { previewResultText, runPreviewFile } from "../../packages/office-tools/dist/index.js";

const [destination] = process.argv.slice(2);
assert(destination, "Usage: node scripts/office-quality-relay/check-workbook-print-coverage.mjs <output-directory>");
const out = resolve(destination);
await mkdir(out, { recursive: true });
const host = { read: (path) => readFile(path), localRunner: hostRunner() };
const limits = { imageWidth: 1400, maxImages: 12, maxImageBytes: 8_000_000 };
const printIds = new Set(["print-columns-split", "chart-split"]);

const cases = [
  {
    label: "independent",
    path: resolve("docs/assets/office-quality-relay/independent/cash-plan.xlsx"),
    coverage: [{ sheet: "Cash flow", pages: [{ page: 1, range: "A1:F28" }, { page: 2, range: "G2:H28" }] }],
    findings: ["print-columns-split", "chart-split"],
  },
  {
    label: "public-0.3.0",
    path: resolve("docs/assets/office-quality-relay/public-0.3.0/cash-plan.xlsx"),
    findings: [],
  },
];

for (const { label, path, coverage, findings } of cases) {
  const result = await runPreviewFile({ path, images: true }, host, limits);
  assert(result.ok && result.level === 2, result.ok ? result.levelNote : result.error);
  assert(result.printCoverage, `${label}: no print coverage (${result.levelNote ?? "no note"})`);
  if (coverage) assert.deepEqual(result.printCoverage, coverage);
  for (const sheet of result.printCoverage) if (!findings.length) assert.equal(sheet.pages.length, 1, `${label}: ${sheet.sheet} prints on ${sheet.pages.length} pages`);
  assert.deepEqual(result.findings.filter(({ id }) => printIds.has(id)).map(({ id }) => id).sort(), [...findings].sort());
  assert.deepEqual(result.images.map(({ page }) => page), result.printCoverage.flatMap((s) => s.pages.map(({ page }) => page)));
  const text = previewResultText(result);
  assert(result.printCoverage.every((s) => text.includes(`prints on page ${s.pages[0].page} (${s.pages[0].range})`)));
  console.log(JSON.stringify({ label, printCoverage: result.printCoverage, timings: result.timings }));
  console.log(text);
  for (const { page, base64 } of result.images) await writeFile(join(out, `${label}-print-${page}.png`), Buffer.from(base64, "base64"));
}

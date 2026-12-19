// Sample files for the README and the docs: a workbook, a deck, a document and
// a contract with its redline, compiled with the built packages and rendered
// to PNG with LibreOffice and Poppler, then framed by scripts/preview-image.py
// (python3 with Pillow). hero.png and redline.png are composed from them.
// Usage: pnpm build && pnpm samples
// Writes docs/assets/samples/<name>-<page>.png, hero.png, redline.png and
// docs/assets/samples/files/<name>.<ext>.
// The specs are fixed; the Office files carry the build time in their
// properties, so their bytes change from run to run, the pictures do not.

import { execFileSync } from "node:child_process";
import { mkdir, readdir, readFile, rm, writeFile } from "node:fs/promises";
import { fileURLToPath } from "node:url";

const root = fileURLToPath(new URL("..", import.meta.url));
const { buildDeck, buildDocument, buildWorkbook } = await import(`${root}packages/office-compile/dist/index.js`);
const { findOfficeTools, renderToPngs } = await import(`${root}packages/office-render/dist/index.js`);
const { editDocument } = await import(`${root}packages/office-edit/dist/index.js`);
const { officePlaybooks } = await import(`${root}packages/office-tools/dist/index.js`);

const source = JSON.parse(await readFile(new URL("../docs/assets/office-quality-relay/source.json", import.meta.url), "utf8"));
const { inputs, months, rows, sheet, locale, title, chartTitle } = source.cashPlan.content;
const { openingCash, monthlyGrowth, fixedCosts, materialsRate, januarySales } = inputs;
const cols = ["B", "C", "D", "E", "F", "G"];
const money = '"$"#,##0';

/** A six-month cash plan: inputs, live formulas, a totals column and a chart. */
const cashFlow = {
  locale,
  title,
  styles: [
    { id: "title", bold: true, fontSize: 14 },
    { id: "head", bold: true, fill: "1F3A5F", fontColor: "FFFFFF", align: "right" },
    { id: "headLeft", bold: true, fill: "1F3A5F", fontColor: "FFFFFF" },
    { id: "usd", numFmt: money },
    { id: "pct", numFmt: "0%" },
    { id: "total", bold: true, numFmt: money, border: "top" },
  ],
  sheets: [
    {
      name: sheet,
      freeze: { rows: 7, cols: 1 },
      columns: [
        { col: "A", width: 26 },
        ...cols.map((col) => ({ col, width: 11 })),
        { col: "H", width: 12 },
      ],
      cells: [
        { ref: "A1", value: title, style: "title" },
        { ref: "A3", value: openingCash.label, role: "label" },
        { ref: "B3", value: openingCash.value, role: "input", style: "usd", note: openingCash.note },
        { ref: "A4", value: monthlyGrowth.label, role: "label" },
        { ref: "B4", value: monthlyGrowth.value, role: "input", style: "pct" },
        { ref: "A5", value: fixedCosts.label, role: "label" },
        { ref: "B5", value: fixedCosts.value, role: "input", style: "usd" },
        { ref: "A6", value: materialsRate.label, role: "label" },
        { ref: "B6", value: materialsRate.value, role: "input", style: "pct" },
        { ref: "A7", value: "Month", style: "headLeft" },
        ...cols.map((col, i) => ({ ref: `${col}7`, value: months[i], style: "head" })),
        { ref: "H7", value: "Total", style: "head" },
        { ref: "A8", value: januarySales.label, role: "label" },
        { ref: "B8", value: januarySales.value, role: "input", style: "usd" },
        ...cols.slice(1).map((col, i) => ({ ref: `${col}8`, formula: `=${cols[i]}8*(1+$B$4)`, role: "calc", style: "usd" })),
        { ref: "A9", value: rows.materials, role: "label" },
        ...cols.map((col) => ({ ref: `${col}9`, formula: `=-${col}8*$B$6`, role: "calc", style: "usd" })),
        { ref: "A10", value: rows.fixedCosts, role: "label" },
        ...cols.map((col) => ({ ref: `${col}10`, formula: "=-$B$5", role: "calc", style: "usd" })),
        { ref: "A11", value: rows.netCashFlow, role: "label", style: { bold: true } },
        ...cols.map((col) => ({ ref: `${col}11`, formula: `=SUM(${col}8:${col}10)`, role: "calc", style: "total" })),
        { ref: "A12", value: rows.closingCash, role: "label", style: { bold: true } },
        { ref: "B12", formula: "=$B$3+B11", role: "calc", style: "total" },
        ...cols.slice(1).map((col, i) => ({ ref: `${col}12`, formula: `=${cols[i]}12+${col}11`, role: "calc", style: "total" })),
        ...[8, 9, 10, 11].map((r) => ({ ref: `H${r}`, formula: `=SUM(B${r}:G${r})`, role: "calc", style: r === 11 ? "total" : "usd" })),
      ],
      charts: [
        {
          type: "column",
          title: chartTitle,
          anchor: "A14",
          widthCols: 12,
          heightRows: 15,
          categories: `'${sheet}'!$B$7:$G$7`,
          series: [{ name: rows.closingCash, values: `'${sheet}'!$B$12:$G$12`, color: "1F4E79" }],
          yAxis: { numFmt: money },
          legend: "none",
        },
      ],
    },
  ],
};

/** A five-slide quarterly update: title, KPIs, chart with key figures, next steps, close. */
const harborBikes = source.harborBikes.content;
const [cover, kpis, evidence, actions, close] = harborBikes.slides;
const [bikes, service] = evidence.chart.series.map(({ values }) => values);
const sum = (values) => values.reduce((total, value) => total + value, 0);
const revenue = sum(bikes) + sum(service);
const change = (values) => Math.round(((values.at(-1) - values[0]) / values[0]) * 100);
const percentChange = (values) => {
  const rounded = change(values);
  return `${rounded > 0 ? "+" : ""}${rounded}%`;
};
const [revenueKpi, serviceKpi, ratingKpi] = kpis.items;
const [serviceStat, bikesStat] = evidence.stats;
const deck = {
  ...harborBikes,
  theme: { colors: { accent: "1F4E79", accent2: "D97706" } },
  slides: [
    cover,
    {
      ...kpis,
      items: [
        { ...revenueKpi, value: `$${revenue}k` },
        { ...serviceKpi, value: `${((sum(service) / revenue) * 100).toFixed(2)}%` },
        ratingKpi,
      ],
    },
    {
      ...evidence,
      stats: [
        { ...serviceStat, value: percentChange(service) },
        { ...bikesStat, value: percentChange(bikes) },
      ],
    },
    actions,
    close,
  ],
};

/** A short policy: headings, a numbered procedure and a table of limits. */
const policy = {
  ...source.expensePolicy.content,
  blocks: source.expensePolicy.content.blocks.map((block) =>
    block.kind === "list" && block.style === "number"
      ? {
          ...block,
          items: block.items.map((item) => {
            if (item === "Keep the receipt, on paper or as a photo") return "Keep the receipts required by the table, on paper or as photos";
            if (item.text === "Attach every receipt") return { ...item, text: "Attach the receipts required by the table" };
            return item;
          }),
        }
      : block,
  ),
};

/** The contract playbook's example and its redline, with the placeholders filled in. */
const contractPlaybook = officePlaybooks().find((p) => p.name === "contract-redline");
const FILL = {
  "[[Client name]]": "Harbor Bikes LLC",
  "[[Supplier name]]": "Ledger & Co",
  "[[Date]]": "1 December 2026",
  "[[Start date]]": "1 January 2027",
  "[[Monthly fee, USD]]": "USD 1,200",
};
const fill = (value) => JSON.parse(JSON.stringify(value).replace(/\[\[[^\]]+\]\]/g, (m) => FILL[m] ?? m));
const contract = fill(contractPlaybook.example.spec);
// The new clause 5 moves "Ending the agreement" to clause 6; the redline
// also fixes the reference to it in clause 1.
const redlinePlan = fill(contractPlaybook.edit.plan);
redlinePlan.ops.push({ op: "replace_text", find: "ends it under clause 5", replace: "ends it under clause 6" });

const DPI = 150;
const MAX_WIDTH = 1600;
const image = (...args) => execFileSync("python3", [`${root}scripts/preview-image.py`, ...args]);

const outDir = `${root}docs/assets/samples`;
const fileDir = `${outDir}/files`;

const tools = findOfficeTools();
if (!tools) {
  console.error("samples: LibreOffice (soffice) and Poppler (pdftoppm) are needed to render the pictures");
  process.exit(1);
}

await mkdir(fileDir, { recursive: true });
for (const name of await readdir(outDir)) if (name.endsWith(".png")) await rm(`${outDir}/${name}`);

const jobs = [
  { name: "cash-flow", ext: "xlsx", frame: "sheet", build: () => buildWorkbook(cashFlow) },
  { name: "q3-update", ext: "pptx", frame: "slide", build: () => buildDeck(deck, { render: "never" }) },
  { name: "expense-policy", ext: "docx", frame: "page", build: () => buildDocument(policy) },
  { name: "services-agreement", ext: "docx", frame: "page", build: () => buildDocument(contract) },
  {
    name: "services-agreement-redline",
    ext: "docx",
    frame: "page",
    build: async () => {
      const base = await buildDocument(contract);
      return base.ok ? editDocument(base.bytes, redlinePlan) : base;
    },
  },
];

let failed = false;
for (const job of jobs) {
  const result = await job.build();
  if (!result.ok) {
    console.error(`${job.name}: ${result.feedback ?? JSON.stringify(result)}`);
    failed = true;
    continue;
  }
  await writeFile(`${fileDir}/${job.name}.${job.ext}`, result.bytes);
  const { pages } = await renderToPngs(result.bytes, job.ext, { tools, dpi: DPI });
  const paths = [];
  for (const [i, png] of pages.entries()) {
    paths.push(`${outDir}/${job.name}-${i + 1}.png`);
    await writeFile(paths.at(-1), png);
  }
  // A sheet or page is cropped to its content; every picture gets a thin border.
  image("frame", job.frame, String(MAX_WIDTH), ...paths);
  console.log(`${job.name}.${job.ext}: ${pages.length} page(s)${result.feedback ? `\n  findings: ${result.feedback.replaceAll("\n", "\n  ")}` : ""}`);
}
if (failed) process.exit(1);

// The README picture: a sheet, a slide and the top of a document page, side by side.
image("strip", `${outDir}/hero.png`, "900", `${outDir}/cash-flow-1.png`, `${outDir}/q3-update-3.png`, `${outDir}/expense-policy-1.png@1.15`);
// An edit: the agreement before and after the redline, tracked changes visible.
image("strip", `${outDir}/redline.png`, "900", `${outDir}/services-agreement-1.png`, `${outDir}/services-agreement-redline-1.png`);
console.log("hero.png, redline.png");

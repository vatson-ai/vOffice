import assert from "node:assert/strict";
import { mkdir, readFile, writeFile } from "node:fs/promises";
import { resolve } from "node:path";
import { buildDeck, buildDocument, buildWorkbook } from "@vatsonai/office-compile";
import { renderToPngs } from "@vatsonai/office-render";

const [sourcePath, outputPath] = process.argv.slice(2);
assert(sourcePath && outputPath, "Usage: node build-public.mjs <source.json> <output-directory>");
const source = JSON.parse(await readFile(sourcePath, "utf8"));

function cashPlanSpec(data) {
  const { inputs, rows } = data;
  const monthColumns = ["B", "C", "D", "E", "F", "G"];
  const money = '"$"#,##0';
  const columns = monthColumns.map((col) => ({ col, width: 11 }));
  const assumptions = [inputs.openingCash, inputs.monthlyGrowth, inputs.fixedCosts, inputs.materialsRate];
  const cells = [
    { ref: "A1", value: data.title, style: "title" },
    ...assumptions.flatMap(({ label, value, note }, index) => {
      const row = index + 3;
      return [
        { ref: "A" + row, value: label, role: "label" },
        { ref: "B" + row, value, role: "input", style: index === 1 || index === 3 ? "pct" : "usd", note },
      ];
    }),
    { ref: "A7", value: "Month", style: "headLeft" },
    ...monthColumns.map((col, i) => ({ ref: col + "7", value: data.months[i], style: "head" })),
    { ref: "H7", value: "Total", style: "head" },
    { ref: "A8", value: inputs.januarySales.label, role: "label" },
    { ref: "A9", value: rows.materials, role: "label" },
    { ref: "A10", value: rows.fixedCosts, role: "label" },
    { ref: "A11", value: rows.netCashFlow, role: "label", style: { bold: true } },
    { ref: "A12", value: rows.closingCash, role: "label", style: { bold: true } },
    ...monthColumns.flatMap((col, i) => {
      const previous = monthColumns[i - 1];
      const sales = i === 0
        ? { ref: "B8", value: inputs.januarySales.value, role: "input", style: "usd" }
        : { ref: col + "8", formula: `=${previous}8*(1+$B$4)`, role: "calc", style: "usd" };
      return [
        sales,
        { ref: col + "9", formula: `=-${col}8*$B$6`, role: "calc", style: "usd" },
        { ref: col + "10", formula: "=-$B$5", role: "calc", style: "usd" },
        { ref: col + "11", formula: `=SUM(${col}8:${col}10)`, role: "calc", style: "total" },
        { ref: col + "12", formula: `=${previous ? previous + "12" : "$B$3"}+${col}11`, role: "calc", style: "total" },
      ];
    }),
    ...[8, 9, 10, 11].map((row) => ({
      ref: "H" + row,
      formula: `=SUM(B${row}:G${row})`,
      role: "calc",
      style: row === 11 ? "total" : "usd",
    })),
  ];
  return {
    locale: data.locale,
    title: data.title,
    styles: [
      { id: "title", bold: true, fontSize: 14 },
      { id: "head", bold: true, fill: "1F3A5F", fontColor: "FFFFFF", align: "right" },
      { id: "headLeft", bold: true, fill: "1F3A5F", fontColor: "FFFFFF" },
      { id: "usd", numFmt: money },
      { id: "pct", numFmt: "0%" },
      { id: "total", bold: true, numFmt: money, border: "top" },
    ],
    sheets: [{
      name: data.sheet,
      freeze: { rows: 7, cols: 1 },
      columns: [{ col: "A", width: 26 }, ...columns, { col: "H", width: 12 }],
      cells,
      charts: [{
        type: "column",
        title: data.chartTitle,
        anchor: "A14",
        widthCols: 12,
        heightRows: 15,
        categories: `'${data.sheet}'!$B$7:$G$7`,
        series: [{ name: rows.closingCash, values: `'${data.sheet}'!$B$12:$G$12`, color: "1F4E79" }],
        yAxis: { numFmt: money },
        legend: "none",
      }],
    }],
  };
}

const jobs = [
  ["expense-policy", "docx", buildDocument, source.expensePolicy.content],
  ["cash-plan", "xlsx", buildWorkbook, cashPlanSpec(source.cashPlan.content)],
  ["harbor-bikes", "pptx", buildDeck, {
    ...source.harborBikes.content,
    theme: { colors: { accent: "1F4E79", accent2: "D97706" } },
  }],
];
await mkdir(outputPath, { recursive: true });
for (const [name, format, build, spec] of jobs) {
  const result = await build(spec, { render: "never" });
  assert(result.ok, result.feedback ?? JSON.stringify(result));
  if (result.feedback) console.log(result.feedback);
  await writeFile(resolve(outputPath, name + "." + format), result.bytes);
  const { pages } = await renderToPngs(result.bytes, format, { dpi: 150 });
  assert(pages.length > 0, "Empty render for " + name);
  for (const [index, page] of pages.entries()) {
    await writeFile(resolve(outputPath, `${name}-${index + 1}.png`), page);
  }
  console.log(`${name}.${format}: ${pages.length} rendered page(s)`);
}

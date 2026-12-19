import assert from "node:assert/strict";
import fs from "node:fs/promises";
import path from "node:path";
import { FileBlob, SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const [sourcePath, outputDir] = process.argv.slice(2);
const { cashPlan: { content } } = JSON.parse(await fs.readFile(sourcePath, "utf8"));
const { inputs, months, rows } = content;
const workbook = Workbook.create();
const sheet = workbook.worksheets.add(content.sheet);
const font = "Arial";
const ink = "#193245";
const accent = "#17685F";
const dollars = '"$"#,##0;("$"#,##0);"$"0';
const range = address => sheet.getRange(address);

sheet.showGridLines = false;
range("A1:A30").format.columnWidthPx = 242;
range("B1:H30").format.columnWidthPx = 113;
range("A1:H30").format.rowHeightPx = 26;
range("A1:H30").format.font = { name: font, size: 11, color: ink };
range("A1:H30").format.verticalAlignment = "center";

sheet.mergeCells("A1:H1");
range("A1").values = [[content.title]];
range("A1:H1").format.rowHeightPx = 46;
range("A1:H1").format.font = { name: font, size: 23, bold: true, color: ink };
range("A3").values = [["Planning assumptions"]];
range("A3:B3").format.font = { name: font, size: 12, bold: true, color: accent };
range("A4:B8").values = [
  [inputs.openingCash.label, inputs.openingCash.value],
  ["January sales", inputs.januarySales.value],
  [inputs.monthlyGrowth.label, inputs.monthlyGrowth.value],
  [inputs.materialsRate.label, inputs.materialsRate.value],
  [inputs.fixedCosts.label, inputs.fixedCosts.value],
];
sheet.mergeCells("C4:H4");
range("C4").values = [[inputs.openingCash.note]];
range("C4").format.font = { name: font, size: 10, color: "#526676" };
range("B4:B8").format.fill = "#E8F4F1";
range("B4:B8").format.font = { name: font, size: 11, bold: true, color: accent };
range("B4:B5").setNumberFormat(dollars);
range("B6:B7").setNumberFormat("0%");
range("B8").setNumberFormat(dollars);

range("A10:H10").values = [["Cash flow (USD)", ...months, "H1 total"]];
range("A10:H10").format.fill = ink;
range("A10:H10").format.font = { name: font, size: 11, bold: true, color: "#FFFFFF" };
range("B10:H10").format.horizontalAlignment = "right";
range("A11:A15").values = [inputs.januarySales.label, rows.materials, rows.fixedCosts, rows.netCashFlow, rows.closingCash].map(label => [label]);
const monthColumns = [..."BCDEFG"];
const grid = Array.from({ length: 5 }, () => []);
for (const [index, column] of monthColumns.entries()) {
  const prior = monthColumns[index - 1];
  grid[0].push(prior ? `=${prior}11*(1+$B$6)` : "=$B$5");
  grid[1].push(`=-${column}11*$B$7`);
  grid[2].push("=-$B$8");
  grid[3].push(`=SUM(${column}11:${column}13)`);
  grid[4].push(`=${prior ? `${prior}15` : "$B$4"}+${column}14`);
}
range("B11:G15").formulas = grid;
range("H11:H14").formulas = [11, 12, 13, 14].map(row => [`=SUM(B${row}:G${row})`]);
range("B11:H15").setNumberFormat(dollars);
range("A12:H12").format.fill = "#F3F6F8";
range("A14:H14").format.fill = "#F3F6F8";
range("A15:H15").format.fill = "#DBEEE9";
range("A14:H15").format.font = { name: font, size: 11, bold: true, color: ink };
range("H11:H14").format.font = { name: font, size: 11, bold: true, color: ink };

workbook.recalculate();
const chart = sheet.charts.add("line");
const series = chart.series.add(rows.closingCash);
series.categories = months;
series.values = range("B15:G15").values[0];
series.categoryFormula = `'${content.sheet}'!$B$10:$G$10`;
series.formula = `'${content.sheet}'!$B$15:$G$15`;
series.fill = accent;
chart.title = content.chartTitle;
chart.titleTextStyle.typeface = font;
chart.titleTextStyle.fontSize = 17;
chart.hasLegend = false;
chart.xAxis = { axisType: "textAxis", textStyle: { typeface: font, fontSize: 13 } };
chart.yAxis = { numberFormatCode: "$#,##0", numberFormatSourceLinked: false, textStyle: { typeface: font, fontSize: 13 } };
chart.setPosition("A17", "H28");

workbook.recalculate();
const outputPath = path.join(outputDir, "cash-plan.xlsx");
await (await SpreadsheetFile.exportXlsx(workbook)).save(outputPath);
const reopened = await SpreadsheetFile.importXlsx(await FileBlob.load(outputPath));
const reopenedSheet = reopened.worksheets.getItem(content.sheet);
const before = reopenedSheet.getRange("G15").values[0][0];
const preview = await reopened.render({
  sheetName: content.sheet, range: "A1:H29", scale: 1.6, format: "png",
});
await fs.writeFile(path.join(outputDir, "cash-plan-1.png"), new Uint8Array(await preview.arrayBuffer()));

reopenedSheet.getRange("B6").values = [[0]];
reopened.recalculate();
const expectedFlatCash = inputs.openingCash.value + months.length *
  (inputs.januarySales.value * (1 - inputs.materialsRate.value) - inputs.fixedCosts.value);
const after = reopenedSheet.getRange("G15").values[0][0];
assert.ok(Math.abs(after - expectedFlatCash) < 1e-8);
assert.notEqual(before, after);
console.log(`XLSX reopen and recalculate at 0% growth: June cash ${before} → ${after}`);

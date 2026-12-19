import fs from "node:fs/promises";
import path from "node:path";
import { pathToFileURL } from "node:url";
import { Presentation, PresentationFile } from "@oai/artifact-tool";

const [sourcePath, workspaceDir, finalPath] = process.argv.slice(2);
const { SKILL_DIR, RUNTIME_PYTHON } = process.env;
const tool = file => path.join(SKILL_DIR, "container_tools", file);
const { applyPresentationChartFont, finalizePresentation } =
  await import(pathToFileURL(tool("artifact_tool_utils.mjs")).href);
const { harborBikes: { content } } = JSON.parse(await fs.readFile(sourcePath, "utf8"));
const [cover, kpis, evidence, actions, close] = content.slides;
const width = 1280;
const height = 720;
const font = "Arial";
const ink = "#163445";
const navy = "#173846";
const teal = "#176D61";
const mint = "#AEE4D1";
const muted = "#4B6574";
const white = "#FFFFFF";

const deck = Presentation.create({ slideSize: { width, height } });

function text(slide, value, left, top, width, height, style = {}) {
  const shape = slide.shapes.add({
    name: value,
    geometry: "textbox",
    position: { left, top, width, height },
    fill: "none",
    line: { fill: "none", width: 0 },
  });
  shape.text = value;
  shape.text.style = {
    typeface: font,
    color: ink,
    fontSize: 24,
    autoFit: "none",
    wrap: "square",
    insets: { left: 0, right: 0, top: 0, bottom: 0 },
    ...style,
  };
}

function addSlide(dark = false) {
  const slide = deck.slides.add();
  slide.background.fill = dark ? navy : white;
  text(slide, content.footer, 76, 655, 720, 25, { color: dark ? mint : muted, fontSize: 17 });
  slide.speakerNotes.textFrame.setText("Source: Office creator comparison shared Harbor Bikes brief and data.");
  return slide;
}

function heading(slide, title) {
  text(slide, title, 76, 61, 1128, 63, { fontSize: 44, bold: true });
}

function bookend(block) {
  const slide = addSlide(true);
  text(slide, content.company, 76, 185, 1128, 42, { color: mint, fontSize: 25, bold: true });
  text(slide, block.title, 76, 250, 1128, 100, { color: white, fontSize: 76, bold: true });
  text(slide, block.subtitle, 76, 368, 1128, 58, { color: white, fontSize: 32 });
}

bookend(cover);

const summary = addSlide();
heading(summary, kpis.title);
for (const [index, item] of kpis.items.entries()) {
  const left = 76 + 385 * index;
  text(summary, item.value, left, 259, 337, 105, { color: teal, fontSize: 76, bold: true });
  text(summary, item.label, left, 375, 305, 83, { fontSize: 28 });
}

const revenue = addSlide();
heading(revenue, evidence.title);
text(revenue, evidence.takeaway, 76, 132, 1128, 41, { color: muted, fontSize: 25 });
text(revenue, evidence.chart.unit, 76, 194, 340, 29, { color: muted, fontSize: 19 });
const chart = revenue.charts.add("bar", {
  position: { left: 76, top: 225, width: 815, height: 383 },
  categories: evidence.chart.categories,
  series: evidence.chart.series.map((series, index) => ({ ...series, fill: [navy, "#228676"][index] })),
  barOptions: { direction: "column", grouping: "clustered", gapWidth: 75 },
  hasLegend: true,
  legend: { position: "bottom", overlay: false, textStyle: { fontSize: 21 } },
  xAxis: { textStyle: { fontSize: 22 } },
  yAxis: { min: 0, max: 60, majorUnit: 15, numberFormatCode: "0", textStyle: { fontSize: 18 } },
  dataLabels: { showValue: evidence.chart.showValues, position: "outEnd", textStyle: { fontSize: 21 } },
});
applyPresentationChartFont(chart, { fontFamily: font });
for (const [index, stat] of evidence.stats.entries()) {
  const top = 255 + index * 151;
  text(revenue, stat.value, 928, top, 276, 76, { color: teal, fontSize: 55, bold: true });
  text(revenue, stat.caption, 928, top + 76, 276, 63, { fontSize: 23 });
}

const plan = addSlide();
heading(plan, actions.title);
const columns = [76, 790, 1060];
text(plan, actions.cards[0].fields[0].label, columns[1], 154, 200, 30, { color: teal, fontSize: 22, bold: true });
text(plan, actions.cards[0].fields[1].label, columns[2], 154, 144, 30, { color: teal, fontSize: 22, bold: true });
for (const [index, card] of actions.cards.entries()) {
  const top = 208 + index * 129;
  text(plan, card.title, columns[0], top, 684, 42, { fontSize: 27, bold: true });
  text(plan, card.body, columns[0], top + 43, 684, 64, { color: muted, fontSize: 23 });
  text(plan, card.fields[0].value, columns[1], top, 242, 42, { fontSize: 23 });
  text(plan, card.fields[1].value, columns[2], top, 144, 42, { fontSize: 23 });
}

bookend(close);

const stagingDir = path.join(workspaceDir, "build");
await fs.mkdir(path.dirname(finalPath), { recursive: true });
const candidatePath = path.join(stagingDir, "candidate.pptx");
await (await PresentationFile.exportPptx(deck)).save(candidatePath);
await finalizePresentation({
  workspaceDir,
  candidatePath,
  finalPath,
  pythonExecutable: RUNTIME_PYTHON,
  integrityValidatorPath: tool("inspect_presentation_package_integrity.py"),
  layoutValidatorPath: tool("inspect_presentation_layout_geometry.py"),
  layoutArgs: ["--expected-slide-size-emu", `${width * 9525},${height * 9525}`, "--validate-heading-fit"],
  explicitTotalSlideCount: 5,
  requiredNativeChartOwnerSlides: [3],
  materializeLiteralChartWorkbooks: true,
  fontPolicy: { basis: "design", families: [font] },
  verifyArtifactToolImport: true,
  receiptPath: path.join(stagingDir, "harbor-bikes.validation.json"),
});

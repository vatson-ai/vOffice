import { columnToIndex, numberFormatPreset } from "@vatsonai/office-spec";
import { previewFile, validatePackage } from "@vatsonai/office-render";
import JSZip from "jszip";
import { beforeAll, describe, expect, it } from "vitest";

import { buildDeck, buildWorkbook } from "../src";
import { DEPTH_DECK, DEPTH_WORKBOOK } from "./depth-specs";

const part = async (zip: JSZip, name: string) => (await zip.file(name)?.async("string")) ?? "";

describe("workbook depth", () => {
  let zip: JSZip;
  let bytes: Uint8Array;
  beforeAll(async () => {
    const r = await buildWorkbook(DEPTH_WORKBOOK, { recalc: "never", evaluate: "never" });
    if (!r.ok) throw new Error("build failed");
    bytes = r.bytes;
    zip = await JSZip.loadAsync(bytes);
  });

  it("is a valid package", async () => {
    expect((await validatePackage(bytes, "xlsx")).issues).toEqual([]);
  });

  it("writes data bars, icon sets, cell rules, top N and text rules", async () => {
    const s = await part(zip, "xl/worksheets/sheet2.xml");
    expect(s).toMatch(/<cfRule type="dataBar"[\s\S]*?<color rgb="FF5B9BD5"\/>/);
    expect(s).toMatch(/<cfRule type="iconSet"[^>]*><iconSet iconSet="3Arrows"/);
    expect(s).toMatch(/<cfRule type="cellIs" dxfId="\d+" priority="\d+" operator="lessThan"><formula>0<\/formula>/);
    expect(s).toMatch(/<cfRule type="top10" dxfId="\d+" priority="\d+" rank="2"/);
    expect(s).toMatch(/<cfRule type="containsText"[^>]*text="North"/);
  });

  it("writes list and decimal validation with titles, prompts and an error style", async () => {
    const s = await part(zip, "xl/worksheets/sheet2.xml");
    expect(s).toMatch(/<dataValidation type="list"[^>]*promptTitle="Region"[^>]*sqref="B2:B7"><formula1>Regions<\/formula1>/);
    expect(s).toMatch(/<dataValidation type="decimal"[^>]*errorStyle="warning"/);
  });

  it("writes sparklines, frozen panes, repeating titles and landscape fit to width", async () => {
    const s = await part(zip, "xl/worksheets/sheet2.xml");
    expect(s).toMatch(/<x14:sparklineGroup[^>]*markers="1"[^>]*high="1"[^>]*low="1"|<x14:sparklineGroup[^>]*high="1"/);
    expect(s).toContain("<xm:f>Sales!C2:C7</xm:f><xm:sqref>I2</xm:sqref>");
    expect(s).toMatch(/<pane xSplit="1" ySplit="1"[^>]*state="frozen"/);
    expect(s).toMatch(/<pageSetup[^>]*fitToHeight="0"[^>]*orientation="landscape"/);
    expect(await part(zip, "xl/workbook.xml")).toContain('<definedName name="_xlnm.Print_Titles" localSheetId="1">Sales!$1:$1</definedName>');
  });

  it("uses the format presets", async () => {
    const styles = await part(zip, "xl/styles.xml");
    expect(styles).toContain('formatCode="#,##0.0,&quot;k&quot;_);');
    expect(styles).toContain('formatCode="0.0%"');
    expect(numberFormatPreset("currency:EUR", "de-DE")).toContain("€");
  });

  it("combines a column and a line chart on a secondary axis, and a 100% stacked chart", async () => {
    const combo = await part(zip, "xl/charts/chart1.xml");
    expect(combo).toContain("<c:barChart>");
    expect(combo).toContain("<c:lineChart>");
    expect(combo.match(/<c:valAx>/g)).toHaveLength(2);
    expect(combo).toContain('<c:axPos val="r"/>');
    expect(await part(zip, "xl/charts/chart2.xml")).toContain('<c:grouping val="percentStacked"/>');
  });

  it("emulates a waterfall over hidden helper columns, without a legend entry for the base", async () => {
    const chart = await part(zip, "xl/charts/chart3.xml");
    expect(chart).toContain('<c:grouping val="stacked"/>');
    expect(chart).toContain("<c:legendEntry><c:idx val=\"0\"/><c:delete val=\"1\"/></c:legendEntry>");
    expect(chart).toContain('<c:plotVisOnly val="0"/>');
    const sheet = await part(zip, "xl/worksheets/sheet3.xml");
    const hidden = [...sheet.matchAll(/<col min="(\d+)" max="(\d+)"[^>]*hidden="1"[^>]*\/>/g)].flatMap((m) =>
      Array.from({ length: Number(m[2]) - Number(m[1]) + 1 }, (_, i) => Number(m[1]) + i),
    );
    // Exactly the columns that hold the four series the chart reads.
    const read = [...chart.matchAll(/<c:val>[\s\S]*?<c:f>[^<]*!\$([A-Z]+)\$/g)].map((m) => columnToIndex(m[1]!) + 1);
    expect(read).toHaveLength(4);
    expect(hidden).toEqual(read);
  });

  it("writes a sheet autofilter", async () => {
    const r = await buildWorkbook({ sheets: [{ name: "Data", autofilter: "A1:B3", cells: [{ ref: "A1", value: "Name" }, { ref: "B1", value: "Amount" }, { ref: "A2", value: "x" }, { ref: "B2", value: 1 }] }] }, { recalc: "never", evaluate: "never" });
    if (!r.ok) throw new Error("build failed");
    expect(await part(await JSZip.loadAsync(r.bytes), "xl/worksheets/sheet1.xml")).toMatch(/<autoFilter ref="A\d+:B\d+"\/>/);
  });

  it("draws the sheets at level 1.5 with the charts", async () => {
    const p = await previewFile(bytes, { images: true });
    expect(p.level).toBe(1.5);
    expect(p.images).toHaveLength(3);
  });
});

describe("deck depth", () => {
  let zip: JSZip;
  let bytes: Uint8Array;
  beforeAll(async () => {
    const r = await buildDeck(DEPTH_DECK, { render: "never" });
    if (!r.ok) throw new Error("build failed");
    expect(r.warnings.filter((w) => w.severity === "error")).toEqual([]);
    bytes = r.bytes;
    zip = await JSZip.loadAsync(bytes);
  });

  it("is a valid package with notes on every slide that has them", async () => {
    expect((await validatePackage(bytes, "pptx")).issues).toEqual([]);
    expect(Object.keys(zip.files).filter((f) => /^ppt\/notesSlides\/notesSlide\d+\.xml$/.test(f)).length).toBe(DEPTH_DECK.slides.length);
    expect(await part(zip, "ppt/notesSlides/notesSlide3.xml")).toContain("Revenue grew, customers dipped.");
  });

  it("embeds the SVG with a real PNG fallback, alt text and a cover crop", async () => {
    const slide = await part(zip, "ppt/slides/slide6.xml");
    expect(slide).toContain("<asvg:svgBlip");
    expect(slide).toContain('descr="Bar drawing of growth"');
    expect(slide).toMatch(/<a:srcRect l="\d+" r="\d+"/);
    const pngs = Object.keys(zip.files).filter((f) => /^ppt\/media\/image-6-\d+\.png$/.test(f));
    const png = await zip.file(pngs[0]!)!.async("uint8array");
    // The fallback is the rasterised drawing, not a placeholder of a few bytes.
    expect(png.length).toBeGreaterThan(1000);
  });

  it("draws icons for KPIs and check marks for the comparison", async () => {
    expect(Object.keys(zip.files).filter((f) => /^ppt\/media\/image-3-\d+\.svg$/.test(f)).length).toBeGreaterThanOrEqual(4);
    const cmp = await part(zip, "ppt/slides/slide8.xml");
    expect(cmp).toContain("<a:tbl>");
    expect(cmp).toContain("Fits our process");
  });

  it("writes the combo chart on two value axes and the waterfall base without fill", async () => {
    const charts = await Promise.all(Object.keys(zip.files).filter((f) => /^ppt\/charts\/chart\d+\.xml$/.test(f)).sort().map((f) => part(zip, f)));
    const combo = charts.find((c) => c.includes("<c:lineChart>") && c.includes("<c:barChart>"))!;
    expect(combo).toBeDefined();
    expect(combo.match(/<c:valAx>/g)).toHaveLength(2);
    const waterfall = charts.find((c) => c.includes('<c:grouping val="stacked"/>'))!;
    expect(waterfall).toMatch(/<c:ser>[\s\S]*?<c:spPr><a:noFill\/>/);
    expect(waterfall).toContain('<c:legendEntry><c:idx val="0"/><c:delete val="1"/></c:legendEntry>');
  });

  it("draws every slide at level 1.5", async () => {
    const p = await previewFile(bytes, { images: true, pages: "1-9", maxImages: 9, maxImageBytes: 20_000_000 });
    expect(p.level).toBe(1.5);
    expect(p.images).toHaveLength(9);
  });
});

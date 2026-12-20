import {
  type DeckSpecInput,
  type DocumentSpecInput,
  FONT_FAMILY,
  parseDeckSpec,
  parseDocumentSpec,
  parseWorkbookSpec,
  type WorkbookSpecInput,
} from "@vatsonai/office-spec";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { compileDeck, compileDocument, compileWorkbook } from "../src";
import { defaultShowValues } from "../src/pptx/compile";
import { defaultFreeze, isReportSheet } from "../src/xlsx/compile";
import { defaultRowPx } from "../src/xlsx/geometry";
import { styleChart } from "../src/xlsx/post-pass";

// The default look, second pass (2026-11-28): Calibri everywhere (Carlito in
// LibreOffice), quiet charts with value labels when there are few points,
// workbooks that read as reports, tables ruled between rows only.

async function part(bytes: Uint8Array, name: string): Promise<string> {
  return (await (await JSZip.loadAsync(bytes)).file(name)?.async("string")) ?? "";
}
async function workbook(input: WorkbookSpecInput) {
  const p = parseWorkbookSpec(input);
  if (!p.ok) throw new Error(JSON.stringify(p.issues));
  return compileWorkbook(p.spec);
}
async function deck(input: DeckSpecInput) {
  const p = parseDeckSpec(input);
  if (!p.ok) throw new Error(JSON.stringify(p.issues));
  return (await compileDeck(p.spec)).bytes;
}
async function document(input: DocumentSpecInput) {
  const p = parseDocumentSpec(input);
  if (!p.ok) throw new Error(JSON.stringify(p.issues));
  return (await compileDocument(p.spec)).bytes;
}

const months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun"];
/** A sheet with a header row, six months of sales and a column chart over them. */
function salesSheet(chart: Record<string, unknown> = {}, rows = 6): WorkbookSpecInput {
  return {
    sheets: [
      {
        name: "Sales",
        cells: [
          { ref: "A1", value: "Month", role: "header" },
          { ref: "B1", value: "Sales", role: "header" },
          ...Array.from({ length: rows }, (_, i) => [
            { ref: `A${i + 2}`, value: months[i % 6]! + (i >= 6 ? ` ${Math.floor(i / 6)}` : "") },
            { ref: `B${i + 2}`, value: 1000 + 100 * i, role: "input" as const, style: { numFmt: '"$"#,##0' } },
          ]).flat(),
        ],
        charts: [{ type: "column", title: "Sales by month", anchor: "D2", categories: `Sales!A2:A${rows + 1}`, series: [{ name: "Sales", values: `Sales!B2:B${rows + 1}` }], ...chart }],
      },
    ],
  };
}

describe("the default font", () => {
  it("is Calibri, metric-compatible with Carlito in LibreOffice", () => {
    expect(FONT_FAMILY).toBe("Calibri");
  });

  it("workbook: every cell format and the chart text use Calibri 11 when the spec names no font", async () => {
    const bytes = await workbook(salesSheet());
    const styles = await part(bytes, "xl/styles.xml");
    const fonts = [...styles.matchAll(/<font>[\s\S]*?<\/font>/g)].map((m) => m[0]);
    expect(fonts.length).toBeGreaterThan(0);
    for (const f of fonts) expect(f).toContain('<name val="Calibri"/>');
    expect(fonts[0]).toContain('<sz val="11"/>');
    expect(await part(bytes, "xl/charts/chart1.xml")).toContain('<a:latin typeface="Calibri"/>');
    expect(defaultRowPx(11)).toBe(20);
    expect(defaultRowPx(10)).toBe(17);
  });

  it("deck: the theme fonts default to Calibri", async () => {
    const p = parseDeckSpec({ title: "T", slides: [{ kind: "title", title: "T" }] });
    expect(p.ok && p.spec.theme.headFont).toBe("Calibri");
    expect(p.ok && p.spec.theme.bodyFont).toBe("Calibri");
  });

  it("document: body, headings and theme use Calibri when the spec names no font", async () => {
    const bytes = await document({ title: "Policy", blocks: [{ kind: "paragraph", text: "Text." }] });
    expect(await part(bytes, "word/styles.xml")).toContain('w:ascii="Calibri"');
    expect(await part(bytes, "word/styles.xml")).not.toContain("Arial");
  });
});

describe("workbook charts", () => {
  it("have no tick marks, a hairline grid, no border and no rounded corners", async () => {
    // Eight months: no labels yet, so the value axis and its grid stay.
    const xml = await part(await workbook(salesSheet({}, 12)), "xl/charts/chart1.xml");
    expect(xml).not.toMatch(/<c:(?:major|minor)TickMark val="(?:out|in|cross)"\/>/);
    expect(xml.match(/<c:minorTickMark val="none"\/>/g)).toHaveLength(2);
    expect(xml).toContain('<c:majorGridlines><c:spPr><a:ln w="6350"><a:solidFill><a:srgbClr val="E5E7EB"/>');
    expect(xml).toContain('<c:roundedCorners val="0"/>');
    expect(xml).toMatch(/<\/c:chart><c:spPr><a:solidFill><a:srgbClr val="FFFFFF"\/><\/a:solidFill><a:ln><a:noFill\/><\/a:ln><\/c:spPr>/);
    expect(xml).toContain('<c:gapWidth val="60"/>');
    expect(xml).not.toContain("<c:dLbls>");
  });

  it("have a calm title: regular weight, ink colour, 13 pt at most", async () => {
    const xml = await part(await workbook(salesSheet()), "xl/charts/chart1.xml");
    expect(xml).toMatch(/<c:title>[\s\S]*?<a:defRPr sz="1300" b="0"><a:solidFill><a:srgbClr val="1F2937"\/>/);
  });

  it("label every point when there are few, in the cells' format, and drop the value axis and grid", async () => {
    const xml = await part(await workbook(salesSheet()), "xl/charts/chart1.xml");
    const labels = /<c:dLbls>[\s\S]*?<\/c:dLbls>/.exec(xml)?.[0] ?? "";
    expect(labels).toContain('<c:numFmt formatCode="&quot;$&quot;#,##0" sourceLinked="0"/>');
    // Every flag written: LibreOffice reads a missing one as on.
    expect(labels).toContain('<c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/>');
    const valAx = /<c:valAx>[\s\S]*?<\/c:valAx>/.exec(xml)?.[0] ?? "";
    expect(valAx).toContain('<c:delete val="1"/>');
    expect(valAx).not.toContain("<c:majorGridlines");
  });

  it("keep the axis when the spec turns labels off or the axis has a title", async () => {
    const off = await part(await workbook(salesSheet({ showValues: false })), "xl/charts/chart1.xml");
    expect(off).not.toContain("<c:dLbls>");
    expect(off).not.toContain('<c:delete val="1"/>');
    const titled = await part(await workbook(salesSheet({ yAxis: { title: "USD" } })), "xl/charts/chart1.xml");
    expect(titled).toContain("<c:dLbls>");
    expect(titled).not.toContain('<c:delete val="1"/>');
  });

  it("styleChart leaves an axis line or grid the chart already styles", () => {
    const own = '<c:chartSpace><c:lang val="en-US"/><c:chart><c:plotArea><c:valAx><c:axId val="1"/><c:scaling/><c:axPos val="l"/><c:majorGridlines/><c:tickLblPos val="nextTo"/><c:spPr><a:ln/></c:spPr><c:crossAx val="2"/></c:valAx></c:plotArea></c:chart></c:chartSpace>';
    const out = styleChart(own);
    expect(out).toContain('<c:tickLblPos val="nextTo"/><c:spPr><a:ln/></c:spPr>');
    expect(out).toContain('<c:lang val="en-US"/><c:roundedCorners val="0"/>');
    expect(styleChart(out)).toBe(out);
  });
});

describe("workbook sheets read as reports", () => {
  const tableSheet = (rows: number, extra: Record<string, unknown> = {}): WorkbookSpecInput => ({
    sheets: [
      {
        name: "Invoices",
        tables: [{ at: "A3", columns: [{ header: "Invoice" }, { header: "Amount (USD)" }], rows: Array.from({ length: rows }, (_, i) => [`INV-${i}`, 100 + i]) }],
        ...extra,
      },
    ],
  });

  it("hide the cell grid on a sheet with a table or a header row, keep it elsewhere, and follow the spec", async () => {
    const sheet = async (input: WorkbookSpecInput) => part(await workbook(input), "xl/worksheets/sheet1.xml");
    expect(await sheet(tableSheet(3))).toMatch(/showGridLines="0"/);
    expect(await sheet(salesSheet())).toMatch(/showGridLines="0"/);
    expect(await sheet({ sheets: [{ name: "Inputs", cells: [{ ref: "A1", value: "Rate" }, { ref: "B1", value: 0.1, role: "input" }] }] })).not.toMatch(/showGridLines="0"/);
    expect(await sheet(tableSheet(3, { gridlines: true }))).not.toMatch(/showGridLines="0"/);
    const p = parseWorkbookSpec(tableSheet(3));
    expect(p.ok && isReportSheet(p.spec.sheets[0]!)).toBe(true);
  });

  it("freeze the header row of a table longer than a screen, not a short one", async () => {
    const long = parseWorkbookSpec(tableSheet(40));
    const short = parseWorkbookSpec(tableSheet(5));
    if (!long.ok || !short.ok) throw new Error("spec");
    expect(defaultFreeze(long.spec.sheets[0]!)).toEqual({ rows: 3, cols: 0 });
    expect(defaultFreeze(short.spec.sheets[0]!)).toBeUndefined();
    const xml = await part(await workbook(tableSheet(40)), "xl/worksheets/sheet1.xml");
    expect(xml).toMatch(/<pane ySplit="3" topLeftCell="A4" activePane="bottomLeft" state="frozen"\/>/);
    // A spec freeze wins.
    const own = await part(await workbook(tableSheet(40, { freeze: { rows: 0, cols: 1 } })), "xl/worksheets/sheet1.xml");
    expect(own).toMatch(/<pane xSplit="1"/);
  });

  it("centre the sheet on the printed page unless the spec says no", async () => {
    expect(await part(await workbook(tableSheet(3)), "xl/worksheets/sheet1.xml")).toMatch(/<printOptions horizontalCentered="1"\/>/);
    expect(await part(await workbook(tableSheet(3, { print: { centre: false } })), "xl/worksheets/sheet1.xml")).not.toMatch(/horizontalCentered/);
  });
});

describe("deck defaults", () => {
  it("label values on columns and bars with up to three series and 12 points, and on one short line", () => {
    expect(defaultShowValues("column", 2, 3)).toBe(true);
    expect(defaultShowValues("bar", 3, 4)).toBe(true);
    expect(defaultShowValues("column", 2, 7)).toBe(false);
    expect(defaultShowValues("column", 4, 2)).toBe(false);
    expect(defaultShowValues("line", 1, 8)).toBe(true);
    expect(defaultShowValues("line", 2, 3)).toBe(false);
    expect(defaultShowValues("area", 1, 3)).toBe(false);
  });

  it("moves the unit of a labelled chart into a caption and drops the value axis", async () => {
    const bytes = await deck({
      title: "Q3",
      slides: [{ kind: "chart", title: "Service passed sales", chart: { type: "column", categories: ["Jul", "Aug", "Sep"], series: [{ name: "Sales", values: [48, 44, 39] }, { name: "Service", values: [31, 38, 42] }], unit: "USD thousands" } }],
    });
    const zip = await JSZip.loadAsync(bytes);
    const chart = await zip.file(Object.keys(zip.files).find((n) => /charts\/chart\d+\.xml$/.test(n))!)!.async("string");
    expect(chart).toMatch(/<c:showVal val="1"\/>/);
    expect(/<c:valAx>[\s\S]*?<\/c:valAx>/.exec(chart)?.[0]).toContain('<c:delete val="1"/>');
    expect(await part(bytes, "ppt/slides/slide1.xml")).toContain("<a:t>USD thousands</a:t>");
  });

  it("rules deck tables between rows only, with no vertical lines", async () => {
    const xml = await part(await deck({ title: "T", slides: [{ kind: "table", title: "Regions", columns: ["Region", "Revenue"], rows: [["North", 520], ["South", 410]] }] }), "ppt/slides/slide1.xml");
    const cells = [...xml.matchAll(/<a:tcPr\b[\s\S]*?<\/a:tcPr>/g)].map((m) => m[0]);
    expect(cells.length).toBeGreaterThan(0);
    for (const c of cells) {
      expect(c).toMatch(/<a:lnL\b[^>]*>\s*<a:noFill\/>/);
      expect(c).toMatch(/<a:lnR\b[^>]*>\s*<a:noFill\/>/);
    }
  });
});

describe("document defaults", () => {
  it("rules tables between rows only: no verticals, no side frame", async () => {
    const xml = await part(await document({ title: "Limits", blocks: [{ kind: "table", columns: ["Category", "Limit"], rows: [["Hotel", "$180"], ["Meals", "$60"]] }] }), "word/document.xml");
    const borders = /<w:tblBorders>[\s\S]*?<\/w:tblBorders>/.exec(xml)?.[0] ?? "";
    expect(borders).toMatch(/<w:left w:val="none"/);
    expect(borders).toMatch(/<w:right w:val="none"/);
    expect(borders).toMatch(/<w:insideV w:val="none"/);
    expect(borders).toMatch(/<w:insideH w:val="single"/);
  });

  it("indents a list a quarter inch less than before: text at 3/8 in, a nested item under its parent's text", async () => {
    const xml = await part(await document({ title: "Steps", blocks: [{ kind: "list", style: "bullet", items: ["One", { text: "Two", level: 1 }] }] }), "word/numbering.xml");
    expect(xml).toMatch(/<w:ind w:left="540" w:hanging="360"\/>/);
    expect(xml).toMatch(/<w:ind w:left="900" w:hanging="360"\/>/);
  });
});

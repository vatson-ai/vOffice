import { describe, expect, it } from "vitest";
import { previewFile } from "../src/preview/preview";
import { buildXlsx, toBytes } from "./fixtures";

async function inspectChart(series: string) {
  const zip = await buildXlsx([
    { name: "Summary", cells: [{ ref: "A1", value: "Cash plan" }] },
    {
      name: "Owner's plan",
      cells: [
        { ref: "D3", value: 0.3 },
        { ref: "D5", formula: "2+3", cached: 5 },
        { ref: "D6", formula: "D5*2" },
        { ref: "E3", value: -7 },
        { ref: "F3", value: 0 },
      ],
    },
  ]);
  const prefix = (xml: string) => xml.replace(/<(\/?)(\w+)/g, "<$1x:$2").replace('xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"', 'xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"');
  const book = (await zip.file("xl/workbook.xml")!.async("string")).replace('sheetId="2"', 'sheetId="2" state="hidden"');
  zip.file("xl/workbook.xml", prefix(book));
  const sheet = (await zip.file("xl/worksheets/sheet1.xml")!.async("string")).replace("</worksheet>", '<drawing r:id="rId1"/></worksheet>');
  zip.file("xl/worksheets/sheet1.xml", prefix(sheet));
  zip.file("xl/worksheets/sheet2.xml", prefix(await zip.file("xl/worksheets/sheet2.xml")!.async("string")));
  zip.file("xl/worksheets/_rels/sheet1.xml.rels", '<Relationships><Relationship Id="rId1" Target="../drawings/drawing1.xml"/></Relationships>');
  zip.file("xl/drawings/drawing1.xml", '<xdr:twoCellAnchor><c:chart r:id="rId1"/></xdr:twoCellAnchor>');
  zip.file("xl/drawings/_rels/drawing1.xml.rels", '<Relationships><Relationship Id="rId1" Target="../charts/chart1.xml"/></Relationships>');
  zip.file("xl/charts/chart1.xml", `<c:chart><c:plotArea><c:barChart>${series}</c:barChart></c:plotArea></c:chart>`);
  return (await previewFile(await toBytes(zip))).findings.filter((f) => f.id.startsWith("chart-"));
}

const point = (index: number, value: number) => `<c:pt idx="${index}"><c:v>${value}</c:v></c:pt>`;
const series = (ref: string, cache = "") => `<c:ser><c:val><c:numRef><c:f>${ref}</c:f>${cache}</c:numRef></c:val></c:ser>`;
const verticalRange = "'owner''s plan'!$D$3:$D$6";

describe("saved workbook chart values", () => {
  it("compares the point index with the source position across a blank and an uncached formula", async () => {
    const cache = `<c:numCache><c:ptCount val="4"/>${point(2, 5)}${point(0, 0.30000000000000004)}</c:numCache>`;
    expect(await inspectChart(series(verticalRange, cache))).toEqual([]);
  });

  it("reports missing and stale points in a horizontal range without conflating adjacent series", async () => {
    const literal = `<c:ser><c:val><c:numLit><c:ptCount val="1"/>${point(0, 3)}</c:numLit></c:val></c:ser>`;
    const cache = `<c:numCache><c:ptCount val="3"/>${point(0, 0.3)}${point(1, 0)}</c:numCache>`;
    expect(await inspectChart(literal + series("'Owner&apos;&apos;s plan'!$D$3:$F$3", cache))).toEqual([
      expect.objectContaining({
        id: "chart-cache-mismatch",
        level: 1,
        severity: "warning",
        message: expect.stringMatching(/Series 2 .*1 stale and 1 missing.*E3 has -7, chart cache has 0/),
      }),
    ]);
  });

  it("detects an absent chart cache for a known formula result", async () => {
    expect(await inspectChart(series("'Owner''s plan'!D5"))).toEqual([
      expect.objectContaining({ id: "chart-cache-mismatch", message: expect.stringContaining("D5 has 5, chart cache has no point") }),
    ]);
  });

  it("leaves an absent chart cache over zero source cells to the empty-chart check", async () => {
    expect((await inspectChart(series("'Owner''s plan'!F3"))).map((f) => f.id)).not.toContain("chart-cache-mismatch");
  });

  it.each(["'Owner''s plan'!D6", "ClosingCash", "'[Other.xlsx]Plan'!D5"])("leaves %s ungraded", async (ref) => {
    expect(await inspectChart(series(ref))).toEqual([]);
  });

  it.each(["#REF!", "Missing!D5"])("detects the broken binding %s even with a populated cache", async (ref) => {
    const cache = `<c:numCache><c:ptCount val="1"/>${point(0, 5)}</c:numCache>`;
    expect(await inspectChart(series(ref, cache))).toEqual([
      expect.objectContaining({ id: "chart-binding-broken", severity: "error", message: expect.stringContaining(ref) }),
    ]);
  });
});

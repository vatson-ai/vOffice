import { PALETTE, parseWorkbookSpec } from "@vatsonai/office-spec";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { compileWorkbook } from "../src/index";
import { between, firstBetween } from "../src/pptx/xml-spans";

// A bar series without `<c:invertIfNegative val="0"/>` lost its sign in
// LibreOffice: -40 was drawn and labelled as 40 to the right of the axis.

const names = ["Revenue", "Plan", "Last year", "Forecast", "Budget", "Other"];

async function chartXml(chart: object, series = 2, rows = 4): Promise<string> {
  const parsed = parseWorkbookSpec({
    title: "Charts",
    sheets: [
      {
        name: "Data",
        cells: Array.from({ length: rows }, (_, r) => [
          { ref: `A${r + 1}`, value: `Region ${r + 1}` },
          ...names.map((_, i) => ({ ref: `${"BCDEFG"[i]}${r + 1}`, value: (r % 2 ? -10 : 20) * (i + 1) })),
        ]).flat(),
        charts: [
          {
            type: "column",
            title: "Result by region",
            anchor: "A12",
            categories: `A1:A${rows}`,
            series: names.slice(0, series).map((name, i) => ({ name, values: `${"BCDEFG"[i]}1:${"BCDEFG"[i]}${rows}` })),
            ...chart,
          },
        ],
      },
    ],
  });
  if (!parsed.ok) throw new Error(JSON.stringify(parsed.issues));
  const zip = await JSZip.loadAsync(await compileWorkbook(parsed.spec));
  return zip.file("xl/charts/chart1.xml")!.async("string");
}

const seriesOf = (xml: string) => between(xml, "<c:ser>", "</c:ser>");
const fills = (xml: string) => seriesOf(xml).map((s) => /<a:srgbClr val="(\w+)"/.exec(s)![1]!);
/** Sum of the channel differences: small for two greys that look alike. */
const apart = (a: string, b: string) => [0, 2, 4].reduce((n, i) => n + Math.abs(Number.parseInt(a.slice(i, i + 2), 16) - Number.parseInt(b.slice(i, i + 2), 16)), 0);

describe("workbook charts with values under zero", () => {
  it.each([
    ["columns", { type: "column" }],
    ["bars", { type: "bar" }],
    ["stacked bars", { type: "bar", stacked: true }],
    ["columns with labels", { type: "column", showValues: true }],
  ])("keep the sign and colour of %s", async (_, chart) => {
    const series = seriesOf(await chartXml(chart));
    expect(series).toHaveLength(2);
    // The schema wants it after the fill and before labels and data.
    for (const s of series) expect(s).toMatch(/<\/c:spPr><c:invertIfNegative val="0"\/><c:(?:dLbls|cat)>/);
  });

  it("leave lines and areas without the bar setting", async () => {
    for (const type of ["line", "area"]) expect(await chartXml({ type })).not.toContain("invertIfNegative");
    const combo = await chartXml({ series: [{ name: "Revenue", values: "B1:B4" }, { name: "Plan", values: "C1:C4", type: "line" }] });
    expect(firstBetween(combo, "<c:barChart>", "</c:barChart>")).toContain("invertIfNegative");
    expect(firstBetween(combo, "<c:lineChart>", "</c:lineChart>")).not.toContain("invertIfNegative");
  });

  it("keep the names of horizontal bars clear of the bars", async () => {
    expect(firstBetween(await chartXml({ type: "bar" }), "<c:catAx>", "</c:catAx>")).toContain('<c:tickLblPos val="low"/>');
  });
});

describe("workbook chart colours", () => {
  it("start with the two accents and can be told apart", async () => {
    const colours = fills(await chartXml({ type: "column" }, 6));
    expect(colours.slice(0, 2)).toEqual([PALETTE.accent, PALETTE.accent2]);
    for (const [i, a] of colours.entries()) for (const b of colours.slice(i + 1)) expect(apart(a, b), `${a} ${b}`).toBeGreaterThan(90);
  });

  it("give each slice of a pie its own colour", async () => {
    for (const type of ["pie", "doughnut"]) {
      const slices = between(await chartXml({ type }, 1), "<c:dPt>", "</c:dPt>").map((s) => /<a:srgbClr val="(\w+)"/.exec(s)![1]);
      expect(slices).toHaveLength(4);
      expect(slices.slice(0, 2)).toEqual([PALETTE.accent, PALETTE.accent2]);
      expect(new Set(slices).size).toBe(4);
    }
  });

  it("keep a colour that the spec names", async () => {
    expect(fills(await chartXml({ series: [{ name: "Revenue", values: "B1:B4", color: "00AA55" }] }))).toEqual(["00AA55"]);
  });
});

describe("shares on workbook pies and doughnuts", () => {
  const labelsOf = async (chart: object, rows = 4) => firstBetween(await chartXml(chart, 1, rows), "<c:dLbls>", "</c:dLbls>");

  it.each(["pie", "doughnut"])("show by default on a %s, in dark text on a white box", async (type) => {
    const labels = (await labelsOf({ type }))!;
    expect(labels).toContain('<c:showPercent val="1"/>');
    expect(labels).toContain('<c:showVal val="0"/>');
    expect(firstBetween(labels, "<c:spPr>", "</c:spPr>")).toContain('<a:solidFill><a:srgbClr val="FFFFFF"/>');
    expect(firstBetween(labels, "<c:txPr>", "</c:txPr>")).toContain(PALETTE.ink);
  });

  it("set no place: a pie then takes the best fit, and Excel allows none on a doughnut", async () => {
    for (const type of ["pie", "doughnut"]) expect(await labelsOf({ type })).not.toContain("<c:dLblPos");
  });

  it("leave out empty slices, and slices of a ring that are too thin for a label", async () => {
    expect(await labelsOf({ type: "pie" })).toContain('formatCode="[=0]&quot;&quot;;0%" sourceLinked="0"');
    expect(await labelsOf({ type: "doughnut" })).toContain('formatCode="[&lt;0.03]&quot;&quot;;0%" sourceLinked="0"');
  });

  it("follow showValues, and stay off by default with more than 8 slices", async () => {
    expect(await labelsOf({ type: "pie", showValues: false })).toBeUndefined();
    expect(await labelsOf({ type: "pie" }, 9)).toBeUndefined();
    expect(await labelsOf({ type: "pie", showValues: true }, 9)).toContain('<c:showPercent val="1"/>');
  });
});

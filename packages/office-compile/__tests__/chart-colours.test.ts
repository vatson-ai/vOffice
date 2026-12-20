import { type DeckSpecInput, parseDeckSpec } from "@vatsonai/office-spec";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { compileDeck } from "../src";
import { contrastRatio } from "../src/pptx/layout";

type Chart = Extract<DeckSpecInput["slides"][number], { kind: "chart" }>["chart"];
type Colors = NonNullable<NonNullable<DeckSpecInput["theme"]>["colors"]>;

/** Distance in OKLab, where about 0.02 is a just visible step and the old near-twins were 0.04 apart. */
function distance(a: string, b: string): number {
  const lab = (hex: string) => {
    const [r, g, bl] = [0, 2, 4].map((i) => {
      const c = Number.parseInt(hex.slice(i, i + 2), 16) / 255;
      return c <= 0.04045 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4;
    }) as [number, number, number];
    const l = Math.cbrt(0.4122214708 * r + 0.5363325363 * g + 0.0514459929 * bl);
    const m = Math.cbrt(0.2119034982 * r + 0.6806995451 * g + 0.1073969566 * bl);
    const s = Math.cbrt(0.0883024619 * r + 0.2817188376 * g + 0.6299787005 * bl);
    return [0.2104542553 * l + 0.793617785 * m - 0.0040720468 * s, 1.9779984951 * l - 2.428592205 * m + 0.4505937099 * s, 0.0259040371 * l + 0.7827717662 * m - 0.808675766 * s];
  };
  const y = lab(b);
  return Math.hypot(...lab(a).map((v, i) => v - y[i]!));
}

function closest(colours: readonly string[]): number {
  return Math.min(...colours.flatMap((a, i) => colours.slice(0, i).map((b) => distance(a, b))));
}

async function parts(chart: Chart, colors?: Colors) {
  const parsed = parseDeckSpec({ title: "Deck", theme: colors && { colors }, slides: [{ kind: "chart", title: "Revenue", chart }] });
  if (!parsed.ok) throw new Error(JSON.stringify(parsed.issues));
  const zip = await JSZip.loadAsync((await compileDeck(parsed.spec)).bytes);
  const read = (pattern: RegExp) => zip.file(Object.keys(zip.files).find((n) => pattern.test(n))!)!.async("string");
  return { chart: await read(/^ppt\/charts\/chart\d+\.xml$/), theme: await read(/^ppt\/theme\/theme1\.xml$/) };
}

const firstFill = (xml: string) => /<c:spPr>[\s\S]*?<a:srgbClr val="([0-9A-F]{6})"/.exec(xml)![1]!;
const blocks = (xml: string, tag: string) => xml.match(new RegExp(`<c:${tag}>[\\s\\S]*?</c:${tag}>`, "g")) ?? [];
const lines = (n: number): Chart => ({ type: "line", categories: ["Q1", "Q2"], series: Array.from({ length: n }, (_, i) => ({ name: `S${i}`, values: [i, i + 1] })) });
const pie = (n: number): Chart => ({ type: "pie", categories: Array.from({ length: n }, (_, i) => `C${i}`), series: [{ name: "Share", values: Array.from({ length: n }, () => 1) }] });

const THEMES: [string, Colors | undefined][] = [
  ["the default theme", undefined],
  ["teal and amber", { accent: "0F766E", accent2: "D97706" }],
  ["two blues", { accent: "1D4ED8", accent2: "0891B2" }],
  ["a grey second accent", { accent: "B91C1C", accent2: "6B7280" }],
  ["an accent as dark as the text", { accent: "111827", accent2: "C2410C" }],
  ["a dark slide", { ink: "FFFFFF", paper: "0B1F33", accent: "F2A541", accent2: "3FB8AF", muted: "E8EEF4" }],
];

describe("deck chart colours", () => {
  it.each(THEMES)("can be told apart with %s", async (_name, colors) => {
    const { chart, theme } = await parts(lines(6), colors);
    const series = blocks(chart, "ser").map(firstFill);
    expect(series).toHaveLength(6);
    expect(closest(series)).toBeGreaterThanOrEqual(0.1);
    for (const colour of series) expect(contrastRatio(colour, colors?.paper ?? "FFFFFF")).toBeGreaterThanOrEqual(1.5);
    const accents = [1, 2, 3, 4, 5, 6].map((i) => new RegExp(`<a:accent${i}><a:srgbClr val="([0-9A-F]{6})"`).exec(theme)![1]);
    expect(accents).toEqual(series);
  });

  it("start with the two accents of the theme", async () => {
    const { chart } = await parts(lines(2), { accent: "0F766E", accent2: "D97706" });
    expect(blocks(chart, "ser").map(firstFill)).toEqual(["0F766E", "D97706"]);
  });

  it("do not repeat in a pie with twelve slices", async () => {
    const { chart } = await parts(pie(12));
    const slices = blocks(chart, "dPt").map(firstFill);
    expect(slices).toHaveLength(12);
    expect(closest(slices)).toBeGreaterThanOrEqual(0.05);
  });

  it("never put the same colour on neighbours, also with one grey for everything", async () => {
    const { chart } = await parts(pie(24), { ink: "6B7280", accent: "6B7280", accent2: "6B7280", muted: "6B7280" });
    const slices = blocks(chart, "dPt").map(firstFill);
    expect(slices).toHaveLength(24);
    slices.slice(2).forEach((colour, i) => expect(colour).not.toBe(slices[i + 1]));
  });

  it.each(THEMES)("leave the share on each slice readable with %s", async (_name, colors) => {
    for (const type of ["pie", "doughnut"] as const) {
      const { chart } = await parts({ ...pie(8), type }, colors);
      const slices = blocks(chart, "dPt").map(firstFill);
      const labels = blocks(chart, "dLbl").map((xml) => /<a:srgbClr val="([0-9A-F]{6})"/.exec(xml)![1]!);
      expect(labels).toHaveLength(8);
      labels.forEach((colour, i) => expect(contrastRatio(colour, slices[i]!)).toBeGreaterThanOrEqual(4));
    }
  });
});

describe("value labels inside deck bars", () => {
  const stack = (type: "column" | "bar", stacked: true | "percent"): Chart => ({
    type,
    stacked,
    showValues: true,
    categories: ["North", "South"],
    series: [120, 80, 60, 3].map((v, i) => ({ name: `S${i}`, values: [v, v + 5] })),
  });
  const bridge: Chart = { type: "waterfall", showValues: true, totalLast: true, categories: ["2025", "Price", "Churn", "2026"], series: [{ name: "EBIT", values: [1200, 300, -8, 1492] }] };
  const STACKS: [string, Chart][] = [
    ["stacked columns", stack("column", true)],
    ["columns stacked to 100%", stack("column", "percent")],
    ["stacked bars", stack("bar", true)],
  ];
  const textColour = (xml: string) => /<a:defRPr\b[^>]*>\s*<a:solidFill>\s*<a:srgbClr val="([0-9A-F]{6})"/.exec(xml)?.[1];
  const labelFill = (xml: string) => /<c:numFmt\b[^>]*\/><c:spPr><a:solidFill><a:srgbClr val="([0-9A-F]{6})"/.exec(xml)?.[1];
  const barSeries = (xml: string) => blocks(blocks(xml, "barChart")[0]!, "ser");

  it.each(STACKS.flatMap(([name, chart]) => THEMES.map(([theme, colors]) => [name, theme, chart, colors] as const)))("read on their own segment in %s with %s", async (_name, _theme, spec, colors) => {
    const { chart } = await parts(spec, colors);
    const series = barSeries(chart);
    expect(series).toHaveLength(4);
    for (const ser of series) {
      const labels = blocks(ser, "dLbls")[0]!;
      expect(contrastRatio(textColour(labels)!, firstFill(ser))).toBeGreaterThanOrEqual(4);
      expect(labelFill(labels)).toBe(firstFill(ser));
    }
  });

  it("read on the bars of a waterfall, and leave the empty cells without a box", async () => {
    const { chart } = await parts(bridge);
    const [base, ...shown] = barSeries(chart);
    expect(blocks(base!, "dLbls")[0]).toBe('<c:dLbls><c:delete val="1"/></c:dLbls>');
    const points = shown.map((ser) => {
      const labels = blocks(ser, "dLbls")[0]!;
      expect(contrastRatio(textColour(labels.replace(/<c:dLbl>[\s\S]*<\/c:dLbl>/, ""))!, firstFill(ser))).toBeGreaterThanOrEqual(4);
      expect(labelFill(labels.replace(/<c:dLbl>[\s\S]*<\/c:dLbl>/, ""))).toBeUndefined();
      return blocks(labels, "dLbl").map((label) => {
        expect(labelFill(label)).toBe(firstFill(ser));
        expect(textColour(label)).toBe("FFFFFF");
        return Number(/<c:idx val="(\d+)"/.exec(label)![1]);
      });
    });
    expect(points).toEqual([[0, 3], [1], [2]]);
  });

  it("stay dark above columns that stand side by side", async () => {
    const { chart } = await parts({ ...stack("column", true), stacked: undefined });
    for (const ser of barSeries(chart)) {
      const labels = blocks(ser, "dLbls")[0]!;
      expect(textColour(labels)).toBe("1F2937");
      expect(labelFill(labels)).toBeUndefined();
    }
  });
});

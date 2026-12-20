import { type DeckSpecInput, parseDeckSpec } from "@vatsonai/office-spec";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { compileDeck } from "../src";

type Slide = DeckSpecInput["slides"][number];
type Chart = Extract<Slide, { kind: "chart" }>["chart"];

async function chartXml(chart: Chart, extra: { aspect?: "16:9" | "4:3"; stats?: { value: string; caption: string }[] } = {}) {
  const parsed = parseDeckSpec({ title: "Deck", aspect: extra.aspect, slides: [{ kind: "chart", title: "Revenue", chart, stats: extra.stats }] });
  if (!parsed.ok) throw new Error(JSON.stringify(parsed.issues));
  const zip = await JSZip.loadAsync((await compileDeck(parsed.spec)).bytes);
  const part = Object.keys(zip.files).find((n) => /^ppt\/charts\/chart\d+\.xml$/.test(n))!;
  const slide = await zip.file("ppt/slides/slide1.xml")!.async("string");
  const frame = /<p:graphicFrame>[\s\S]*?<a:ext cx="(\d+)" cy="(\d+)"/.exec(slide)!;
  return { xml: await zip.file(part)!.async("string"), w: Number(frame[1]) / 914400, h: Number(frame[2]) / 914400 };
}

const gapOf = (xml: string) => Number(/<c:gapWidth val="(\d+)"/.exec(xml)![1]);
const categoryAxis = (xml: string) => /<c:catAx>[\s\S]*?<\/c:catAx>/.exec(xml)![0];
const labelRotation = (xml: string) => /<c:txPr>\s*<a:bodyPr([^>]*)\/>/.exec(categoryAxis(xml))![1]!.trim();
const labelSize = (xml: string) => Number(/<c:txPr>[\s\S]*?<a:defRPr sz="(\d+)"/.exec(categoryAxis(xml))![1]) / 100;

const one = (name: string, values: number[]) => [{ name, values }];
const REGIONS = ["Northern Europe and the Baltic states", "Germany, Austria and Switzerland", "Central and Eastern Europe", "Southern Europe and Turkey", "Middle East and Africa", "Asia Pacific without Japan"];

describe("bar thickness", () => {
  it.each([1, 2, 3])("keeps %i columns from turning into slabs", async (n) => {
    const { xml, w } = await chartXml({ type: "column", categories: ["A", "B", "C"].slice(0, n), series: one("Revenue", [12, 18, 15].slice(0, n)) });
    expect(w / n / (1 + gapOf(xml) / 100)).toBeLessThanOrEqual(2.05);
  });

  it("keeps two horizontal bars from turning into slabs", async () => {
    const { xml, h } = await chartXml({ type: "bar", categories: ["Actual", "Plan"], series: one("Revenue", [12, 18]) });
    expect(h / 2 / (1 + gapOf(xml) / 100)).toBeLessThanOrEqual(0.95);
  });

  it("counts the bars that stand side by side, and a stack as one", async () => {
    const series = [{ name: "Revenue", values: [12, 18] }, { name: "Plan", values: [10, 20] }];
    const side = await chartXml({ type: "column", categories: ["Q1", "Q2"], series });
    const stack = await chartXml({ type: "column", categories: ["Q1", "Q2"], series, stacked: true });
    expect(side.w / 2 / (2 + gapOf(side.xml) / 100)).toBeLessThanOrEqual(1.65);
    expect(gapOf(stack.xml)).toBeGreaterThan(gapOf(side.xml));
  });

  it("leaves the gap of a chart with enough categories alone", async () => {
    const { xml } = await chartXml({ type: "column", categories: REGIONS.map((_, i) => `Q${i}`).concat("Q7", "Q8"), series: one("Revenue", [1, 2, 3, 4, 5, 6, 7, 8]) });
    expect(gapOf(xml)).toBe(80);
  });
});

describe("long category names", () => {
  const chart: Chart = { type: "column", categories: REGIONS, series: one("Revenue", [12, 18, 31, 9, 7, 22]) };

  it("stay level in a chart beside key figures and on a 4:3 slide", async () => {
    const beside = await chartXml(chart, { stats: [{ value: "31%", caption: "Share" }] });
    const narrow = await chartXml(chart, { aspect: "4:3" });
    expect(labelRotation(beside.xml)).toBe('rot="0" vert="horz"');
    expect(labelRotation(narrow.xml)).toBe('rot="0" vert="horz"');
    expect(labelSize(beside.xml)).toBeGreaterThanOrEqual(11);
  });

  it("stay level on both category axes of a combo chart and in a waterfall", async () => {
    const stats = [{ value: "31%", caption: "Share" }];
    const combo = await chartXml({ type: "column", categories: REGIONS.slice(0, 4), series: [{ name: "Revenue", values: [12, 18, 31, 9] }, { name: "Margin", values: [0.1, 0.2, 0.3, 0.2], type: "line", secondaryAxis: true }] }, { stats });
    const waterfall = await chartXml({ type: "waterfall", categories: REGIONS.slice(0, 4), series: one("Revenue", [12, 18, 31, 9]) }, { stats });
    for (const { xml } of [combo, waterfall]) {
      expect(labelRotation(xml)).toBe('rot="0" vert="horz"');
      expect(xml).not.toContain('rot="21600000"');
    }
  });

  it("are left to the program when they cannot be read level", async () => {
    const months = Array.from({ length: 20 }, (_, i) => `Reporting period number ${i + 1}`);
    const { xml } = await chartXml({ type: "column", categories: months, series: one("Revenue", months.map((_, i) => i + 1)) });
    expect(labelRotation(xml)).toBe("");
    expect(labelSize(xml)).toBe(13);
  });

  it("change nothing for short names", async () => {
    const { xml } = await chartXml({ type: "line", categories: ["Jan", "Feb", "Mar"], series: one("Revenue", [1, 2, 3]) });
    expect(labelRotation(xml)).toBe("");
    expect(labelSize(xml)).toBe(13);
  });
});

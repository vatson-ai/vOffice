import { type DeckSpecInput, parseDeckSpec } from "@vatsonai/office-spec";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { compileDeck } from "../src";

type Chart = Extract<DeckSpecInput["slides"][number], { kind: "chart" }>["chart"];
type Value = number | null;
const EMU = 914_400;
/** Height of a value label and width of a one-digit one, in inches. */
const LABEL_H = 0.23;
const DIGIT_W = 0.15;

const blocks = (xml: string, tag: string) => xml.match(new RegExp(`<c:${tag}>[\\s\\S]*?</c:${tag}>`, "g")) ?? [];

/** `rows` holds the values of each series. */
async function stack(rows: Value[][], extra: Partial<Chart> = {}) {
  const chart = { type: "column", stacked: true, showValues: true, categories: rows[0]!.map((_, i) => `C${i + 1}`), series: rows.map((values, i) => ({ name: `S${i + 1}`, values })), ...extra } as Chart;
  const parsed = parseDeckSpec({ title: "Deck", slides: [{ kind: "chart", title: "Revenue", chart }] });
  if (!parsed.ok) throw new Error(JSON.stringify(parsed.issues));
  const zip = await JSZip.loadAsync((await compileDeck(parsed.spec)).bytes);
  const slide = await zip.file("ppt/slides/slide1.xml")!.async("string");
  const [, cx, cy] = /<p:graphicFrame>[\s\S]*?<a:ext cx="(\d+)" cy="(\d+)"/.exec(slide)!;
  const xml = await zip.file(Object.keys(zip.files).find((n) => /^ppt\/charts\/chart\d+\.xml$/.test(n))!)!.async("string");
  const series = blocks(blocks(xml, "barChart")[0]!, "ser").map((ser) => {
    const labels = blocks(ser, "dLbls")[0]!;
    return { labels, points: new Map(blocks(labels, "dLbl").map((p) => [Number(/<c:idx val="(\d+)"/.exec(p)![1]), p])) };
  });
  /** How far a label is moved from the middle of its segment towards higher values, in inches. */
  const shift = (s: number, category: number) => {
    const layout = /<c:layout>[\s\S]*?<\/c:layout>/.exec(series[s]!.points.get(category) ?? "")?.[0];
    if (!layout) return 0;
    const at = (axis: string) => Number(new RegExp(`<c:${axis} val="([^"]+)"`).exec(layout)?.[1] ?? 0);
    if (chart.type === "bar") {
      expect(at("y")).toBe(0);
      return (at("x") * Number(cx)) / EMU;
    }
    expect(at("x")).toBe(0);
    return (-at("y") * Number(cy)) / EMU;
  };
  return { series, shift };
}

describe("value labels of thin neighbours in a stack", () => {
  it.each(["column", "bar"] as const)("stand side by side in a %s", async (type) => {
    const size = type === "column" ? LABEL_H : DIGIT_W;
    for (const stacked of [true, "percent"] as const) {
      const { shift } = await stack([[400, 300], [6, 90], [5, 80], [4, 70]], { type, stacked });
      // The segments are at most 0.15 in apart, so nearly all of the distance has to come from the shift.
      const apart = type === "column" ? size - 0.07 : 0.05;
      expect(shift(2, 0) - shift(1, 0)).toBeGreaterThan(apart);
      expect(shift(3, 0) - shift(2, 0)).toBeGreaterThan(apart);
      expect([0, 1, 2, 3].map((s) => shift(s, 1))).toEqual([0, 0, 0, 0]);
      expect(Math.abs(shift(0, 0))).toBeLessThan(0.05);
    }
  });

  it("stand apart under the zero line too", async () => {
    const { shift } = await stack([[400, 10], [-300, -10], [-4, -10], [-5, -10]]);
    expect(shift(2, 0) - shift(3, 0)).toBeGreaterThan(LABEL_H - 0.07);
  });

  it("keep their box and the number format", async () => {
    const { series } = await stack([[400], [6], [5]], { numFmt: '#,##0.0 "kg"' });
    const label = series[2]!.points.get(0)!;
    expect(label).toContain("<c:layout>");
    expect(label).toContain("<c:spPr><a:solidFill>");
    expect(/<c:numFmt\b[^>]*>/.exec(label)![0]).toBe(/<c:numFmt\b[^>]*>/.exec(series[2]!.labels.replace(/<c:dLbl>[\s\S]*<\/c:dLbl>/, ""))![0]);
  });

  it("count the width of the number in a bar", async () => {
    const rows = [[400_000], [40_000], [40_000]];
    expect((await stack(rows, { type: "bar" })).shift(2, 0)).toBe(0);
    expect((await stack(rows, { type: "bar", numFmt: '#,##0.00 "thousand EUR"' })).shift(2, 0)).toBeGreaterThan(0.1);
  });
});

describe("zeros in a stack", () => {
  const formatOf = (label: string) => /formatCode="([^"]*)"/.exec(label)![1];

  it("have no label and no box, and get one when the number changes", async () => {
    const { series } = await stack([[300, 0, 200], [0, 200, null], [90, 0, 5]]);
    expect(series.map((s) => [...s.points.keys()])).toEqual([[1], [0], [1]]);
    for (const [s, i] of [[0, 1], [1, 0], [2, 1]] as const) {
      const label = series[s]!.points.get(i)!;
      expect(formatOf(label)).toBe("#,##0;-#,##0;;");
      expect(label).not.toContain("<c:spPr>");
      expect(formatOf(series[s]!.labels.replace(/<c:dLbl>[\s\S]*<\/c:dLbl>/, ""))).toBe("#,##0");
    }
  });

  it("show once when a whole category is zero", async () => {
    const { series } = await stack([[300, null], [10, 0], [90, 0]]);
    // The first series has no number there; the last one hides its zero.
    expect(series.map((s) => s.points.get(1)).map((label) => label && formatOf(label))).toEqual([undefined, "#,##0", "#,##0;-#,##0;;"]);
  });

  it.each(["column", "bar"] as const)("stand clear of the axis line and the category name in a %s", async (type) => {
    const half = (type === "column" ? LABEL_H : DIGIT_W) / 2;
    for (const stacked of [true, "percent"] as const) {
      const { shift } = await stack([[300, null], [10, 0], [90, 0]], { type, stacked });
      expect(shift(1, 1)).toBeGreaterThan(half);
      expect(shift(1, 1)).toBeLessThan(half + 0.15);
    }
    expect((await stack([[300, 0], [-20, 0]], { type })).shift(0, 1)).toBeGreaterThan(half);
    expect((await stack([[-300, 0], [-20, 0]], { type })).shift(0, 1)).toBeLessThan(-2 * half);
  });

  it("move by half the width of a long number in a bar", async () => {
    const { series, shift } = await stack([[300, 0], [10, 0]], { type: "bar", numFmt: '0.0 "thousand EUR"' });
    expect(shift(0, 1)).toBeGreaterThan(0.4);
    expect(series[0]!.points.get(1)).toContain("<c:spPr><a:solidFill>");
    expect(formatOf(series[0]!.points.get(1)!)).toBe("0.0 &quot;thousand EUR&quot;");
  });

  it("keep the sign that the format has for them", async () => {
    const { series } = await stack([[300], [0]], { numFmt: '#,##0;-#,##0;"n/a"' });
    expect(series[1]!.points.size).toBe(0);
    const two = await stack([[300], [0]], { numFmt: "#,##0;(#,##0)" });
    expect(formatOf(two.series[1]!.points.get(0)!)).toBe("#,##0;(#,##0);;");
  });
});

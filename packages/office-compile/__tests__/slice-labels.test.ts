import { type DeckSpecInput, parseDeckSpec } from "@vatsonai/office-spec";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { compileDeck } from "../src";

type Round = "pie" | "doughnut";
const NAMES = ["Licences", "Services", "Support", "Training", "Hosting", "Hardware", "Travel", "Other"];
const EMU = 914_400;

const blocks = (xml: string, tag: string) => xml.match(new RegExp(`<c:${tag}>[\\s\\S]*?</c:${tag}>`, "g")) ?? [];
const num = (xml: string, tag: string) => Number(new RegExp(`<c:${tag} val="([^"]+)"`).exec(xml)?.[1]);

async function chartOf(type: Round, values: number[], extra: Partial<Extract<DeckSpecInput["slides"][number], { kind: "chart" }>> = {}) {
  const parsed = parseDeckSpec({ title: "Deck", slides: [{ kind: "chart", title: "Revenue", ...extra, chart: { type, categories: NAMES.slice(0, values.length), series: [{ name: "Revenue", values }] } }] });
  if (!parsed.ok) throw new Error(JSON.stringify(parsed.issues));
  const zip = await JSZip.loadAsync((await compileDeck(parsed.spec)).bytes);
  const slide = await zip.file("ppt/slides/slide1.xml")!.async("string");
  const [, cx, cy] = /<p:graphicFrame>[\s\S]*?<a:ext cx="(\d+)" cy="(\d+)"/.exec(slide)!;
  const xml = await zip.file(Object.keys(zip.files).find((n) => /^ppt\/charts\/chart\d+\.xml$/.test(n))!)!.async("string");
  return { xml, w: Number(cx) / EMU, h: Number(cy) / EMU };
}

/** Boxes of the labels that are placed outside, in inches, from the saved plot area and offsets. */
function outsideBoxes({ xml, w, h }: Awaited<ReturnType<typeof chartOf>>, type: Round, values: number[]) {
  const plot = /<c:plotArea><c:layout>[\s\S]*?<\/c:layout>/.exec(xml)?.[0] ?? "";
  const side = num(plot, "w") * w;
  expect(num(plot, "h") * h).toBeCloseTo(side, 2);
  const centre = { x: num(plot, "x") * w + side / 2, y: num(plot, "y") * h + side / 2 };
  const total = values.reduce((a, b) => a + b, 0);
  const [bw, bh] = [0.34, 0.25];
  let before = 0;
  const boxes = blocks(xml, "dLbl").flatMap((label, i) => {
    const angle = ((before + values[i]! / 2) / total) * 2 * Math.PI;
    before += values[i]!;
    if (!label.includes("<c:manualLayout>")) return [];
    const [sin, cos] = [Math.sin(angle), Math.cos(angle)];
    const from = (side / 2) * (type === "pie" ? 0.5 : 0.775);
    if (type === "pie") expect(label).toContain('<c:dLblPos val="ctr"/>');
    return [{ i, x: centre.x + from * sin + num(label, "x") * w, y: centre.y - from * cos + num(label, "y") * h }];
  });
  return { boxes, centre, radius: side / 2, bw, bh };
}

describe("shares of thin slices", () => {
  const CASES: [Round, number[], number[]][] = (["pie", "doughnut"] as const).flatMap((type) => [
    [type, [60, 30, 5, 2, 2, 1], [3, 4, 5]],
    [type, [2, 60, 1, 30, 7], [0, 2]],
    [type, [97, 1, 1, 1], [1, 2, 3]],
    [type, [1, 1, 48, 1, 1, 46, 1, 1], [0, 1, 3, 4, 6, 7]],
  ] as [Round, number[], number[]][]);

  it.each(CASES)("stand apart outside a %s of %j", async (type, values, thin) => {
    for (const extra of [{}, { stats: [{ value: "42", caption: "Customers" }] }]) {
      const made = await chartOf(type, values, extra);
      const { boxes, centre, radius, bw, bh } = outsideBoxes(made, type, values);
      expect(boxes.map((b) => b.i)).toEqual(expect.arrayContaining(thin));
      boxes.forEach((a, n) => {
        expect(Math.hypot(a.x - centre.x, a.y - centre.y)).toBeGreaterThan(radius);
        expect(a.x - bw / 2).toBeGreaterThanOrEqual(0);
        expect(a.y - bh / 2).toBeGreaterThanOrEqual(0);
        expect(a.y + bh / 2).toBeLessThanOrEqual(made.h);
        for (const b of boxes.slice(0, n)) expect(Math.abs(a.x - b.x) >= bw - 0.005 || Math.abs(a.y - b.y) >= bh - 0.005).toBe(true);
      });
    }
  });

  it.each(["pie", "doughnut"] as const)("sit on a box in the colour of their slice in a %s", async (type) => {
    const { xml } = await chartOf(type, [60, 30, 5, 2, 2, 1]);
    const fills = blocks(xml, "dPt").map((p) => /<a:srgbClr val="([0-9A-F]{6})"/.exec(p)![1]);
    const boxes = blocks(xml, "dLbl").map((l) => /<c:numFmt\b[^>]*\/>\s*<c:spPr><a:solidFill><a:srgbClr val="([0-9A-F]{6})"/.exec(l)?.[1]);
    expect(boxes).toEqual(fills);
  });

  it.each(["pie", "doughnut"] as const)("leave a %s of wide slices at its full size", async (type) => {
    const { xml } = await chartOf(type, [45, 35, 20]);
    expect(xml).toContain("<c:plotArea><c:layout/>");
    expect(xml).not.toContain("<c:manualLayout>");
  });
});

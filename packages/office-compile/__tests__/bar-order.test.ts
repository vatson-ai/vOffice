import { type DeckSpecInput, parseDeckSpec } from "@vatsonai/office-spec";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { compileDeck } from "../src";

type Chart = Extract<DeckSpecInput["slides"][number], { kind: "chart" }>["chart"];

async function axes(extra: Partial<Chart>) {
  const chart = {
    type: "bar",
    categories: ["First", "Second", "Third"],
    series: [
      { name: "Revenue", values: [12, 18, 9] },
      { name: "Plan", values: [11, 19, -4] },
    ],
    ...extra,
  } as Chart;
  const parsed = parseDeckSpec({ title: "Deck", slides: [{ kind: "chart", title: "Revenue", chart }] });
  if (!parsed.ok) throw new Error(JSON.stringify(parsed.issues));
  const zip = await JSZip.loadAsync((await compileDeck(parsed.spec)).bytes);
  const xml = await zip.file(Object.keys(zip.files).find((n) => /^ppt\/charts\/chart\d+\.xml$/.test(n))!)!.async("string");
  const value = (axis: string, tag: string) => new RegExp(`<c:${tag} val="([^"]+)"`).exec(new RegExp(`<c:${axis}>[\\s\\S]*?</c:${axis}>`).exec(xml)![0])?.[1];
  const names = [...xml.matchAll(/<c:tx>[\s\S]*?<c:v>([^<]*)<\/c:v>/g)].map((m) => m[1]);
  return { value, names };
}

describe("horizontal bar charts on slides", () => {
  it.each([false, true, "percent"] as const)("read from top to bottom with the value axis below (stacked: %s)", async (stacked) => {
    const { value } = await axes({ stacked, showValues: false });
    expect(value("catAx", "orientation")).toBe("maxMin");
    // The axis is turned, so its far end is the bottom of the chart, and "low" would be the top.
    expect(value("valAx", "crosses")).toBe("max");
    expect(value("valAx", "tickLblPos")).toBe("nextTo");
  });

  it("keep category names at the edge, clear of bars under zero", async () => {
    expect((await axes({})).value("catAx", "tickLblPos")).toBe("low");
  });

  it("keep the series in the order of the spec, which chart edits rely on", async () => {
    expect((await axes({})).names).toEqual(["Revenue", "Plan"]);
  });

  it("leave columns alone", async () => {
    const { value } = await axes({ type: "column", showValues: false });
    expect(value("catAx", "orientation")).toBe("minMax");
    expect(value("valAx", "crosses")).toBe("autoZero");
  });
});

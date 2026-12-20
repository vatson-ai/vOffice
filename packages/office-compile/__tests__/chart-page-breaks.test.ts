import { findOfficeTools, hostRunner, previewFile } from "@vatsonai/office-render";
import { parseWorkbookSpec, type WorkbookSpecInput } from "@vatsonai/office-spec";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { compileWorkbook } from "../src/index";

// A page edge of the print cut charts in half: the plot on one page, the legend on the next.

const table = (rows: number, at = "A1") => ({
  name: "T",
  at,
  columns: [{ header: "Item" }, { header: "Plan" }],
  rows: Array.from({ length: rows }, (_, i) => [`Item ${i + 1}`, 100 + i]),
});
const chart = (anchor: string, more: object = {}) => ({ type: "column", title: anchor, categories: "A2:A7", series: [{ name: "Plan", values: "B2:B7" }], anchor, ...more });

async function sheetXml(sheet: object) {
  const r = parseWorkbookSpec({ locale: "en-GB", sheets: [{ name: "S", title: false, cells: [], ...sheet }] } as WorkbookSpecInput);
  if (!r.ok) throw new Error(JSON.stringify(r.issues));
  const zip = await JSZip.loadAsync(await compileWorkbook(r.spec));
  return zip.file("xl/worksheets/sheet1.xml")!.async("string");
}

/** The first row (1-based) of each page that starts with a saved break. */
const pageStarts = async (sheet: object) => [...(await sheetXml(sheet)).matchAll(/<brk id="(\d+)"/g)].map((m) => Number(m[1]) + 1);

describe("page breaks above charts", () => {
  it("starts a new page above each row of charts that a page edge would cut", async () => {
    const charts = [12, 29, 46, 63].flatMap((row) => [chart(`A${row}`), chart(`J${row}`)]);
    expect(await pageStarts({ tables: [table(8)], charts })).toEqual([29, 63]);
  });

  it("takes the heading of the chart along", async () => {
    const cells = [{ ref: "A40", value: "Plan by item", role: "header" }];
    expect(await pageStarts({ tables: [table(36)], cells, charts: [chart("A41"), chart("A58")] })).toEqual([40]);
  });

  it("takes a chart beside it along when the break would cut that one", async () => {
    expect(await pageStarts({ tables: [table(8)], print: { landscape: true }, charts: [chart("A14"), chart("J24"), chart("A40")] })).toEqual([14, 40]);
  });

  it("counts the rows that repeat on each page and the rows the notes take", async () => {
    const sheet = { tables: [table(80)], charts: [chart("E2"), chart("E36"), chart("E60")], print: { repeatRows: 1, landscape: true } };
    expect(await pageStarts(sheet)).toEqual([60]);
    const notes = ["Plan figures come from the budget.", "Figures for June are preliminary."];
    expect(await pageStarts({ tables: [table(28)], notes, charts: [chart("A31", { heightRows: 20 }), chart("A53", { heightRows: 20 })] })).toEqual([34]);
  });

  it("adds none when every chart is whole, is taller than a page, or the sheet fits one page", async () => {
    expect(await pageStarts({ tables: [table(120)], charts: [chart("E2")] })).toEqual([]);
    expect(await pageStarts({ tables: [table(60)], charts: [chart("A63", { heightRows: 80 })] })).toEqual([]);
    expect(await pageStarts({ tables: [table(30)], charts: [chart("A34")] })).toEqual([]);
  });

  it("saves the breaks where the file format expects them", async () => {
    const xml = await sheetXml({ tables: [table(8)], charts: [12, 29, 46].map((row) => chart(`A${row}`)), print: { landscape: true } });
    const order = ["<pageSetup", "<rowBreaks", "<drawing", "<tableParts"].map((t) => xml.indexOf(t));
    expect(order.every((at) => at > 0)).toBe(true);
    expect([...order].sort((a, b) => a - b)).toEqual(order);
    expect(xml).toContain('<rowBreaks count="2" manualBreakCount="2"><brk id="28" max="16383" man="1"/>');
  });
});

const tools = findOfficeTools();
describe.skipIf(!tools)("page breaks above charts, printed", () => {
  it("leaves no chart cut across pages", async () => {
    const charts = [12, 29, 46, 63].flatMap((row) => [chart(`A${row}`), chart(`J${row}`)]);
    const r = parseWorkbookSpec({ locale: "en-GB", sheets: [{ name: "S", title: false, cells: [], tables: [table(8)], charts }] } as WorkbookSpecInput);
    if (!r.ok) throw new Error("spec");
    const preview = await previewFile(await compileWorkbook(r.spec), { runner: hostRunner() });
    expect(preview.printCoverage?.[0]?.pages.length).toBe(3);
    expect(preview.findings.filter((f) => f.id === "chart-split")).toEqual([]);
  }, 60_000);
});

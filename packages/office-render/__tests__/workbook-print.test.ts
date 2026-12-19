import { describe, expect, it } from "vitest";
import { findOfficeTools, hostRunner, previewFile } from "../src";
import { buildPrintProbe, printFindings, printMarker, readPrintMarker, type PrintPage } from "../src/preview/print";
import { parseWorkbook, type WorkbookModel } from "../src/preview/workbook";
import { buildXlsx, toBytes, type FixtureCell } from "./fixtures";

const tools = findOfficeTools();

const grid = (rows: number, cols: number, prefix = "") =>
  Array.from({ length: rows * cols }, (_, i): FixtureCell => {
    const r = Math.floor(i / cols) + 1;
    const c = (i % cols) + 1;
    return { ref: `${String.fromCharCode(64 + c)}${r}`, value: c === 1 ? `${prefix}Row ${r}` : r * 10 + c };
  });

const range = (a: number, b: number) => new Set(Array.from({ length: b - a + 1 }, (_, i) => a + i));
const page = (n: number, cols: [number, number] | number[], rows: [number, number], sheet = 0): PrintPage => ({
  page: n,
  sheet,
  cols: cols.length === 2 && cols[1]! > cols[0]! + 0 ? range(cols[0]!, cols[1]!) : new Set(cols),
  rows: range(rows[0], rows[1]),
});

const model = (charts: { title?: string; anchor: { c0: number; r0: number; c1: number; r1: number } }[], extra: { name: string; hidden: boolean }[] = []) =>
  ({ sheets: [{ name: "Cash flow", hidden: false, charts }, ...extra.map((s) => ({ ...s, charts: [] }))] }) as unknown as WorkbookModel;

describe("print markers", () => {
  it("round-trip and reject other words", () => {
    for (let i = 0; i < 5000; i++) expect(readPrintMarker(printMarker(i))).toBe(i);
    for (const word of ["zq", "zq1", "Total", "$1", "zq03x"]) expect(readPrintMarker(word)).toBeNull();
  });
});

describe("print findings from page ranges", () => {
  const chart = { title: "Closing cash by month", anchor: { c0: 0, r0: 15, c1: 8, r1: 28 } };

  it("reports columns split across pages and the chart cut by the break", () => {
    const { findings, coverage } = printFindings(model([chart]), [page(1, [1, 5], [1, 30]), page(2, [6, 8], [2, 30])]);
    expect(findings.map((f) => f.id)).toEqual(["print-columns-split", "chart-split"]);
    expect(findings[0]!.message).toContain("page 1 A1:E30, page 2 F2:H30");
    expect(findings[1]!.message).toContain("pages 1 and 2");
    expect(coverage).toEqual([{ sheet: "Cash flow", pages: [{ page: 1, range: "A1:E30" }, { page: 2, range: "F2:H30" }] }]);
  });

  it("still reports a column split when the label column repeats on every page", () => {
    const { findings } = printFindings(model([]), [page(1, [1, 5], [1, 30]), page(2, [1, 6, 7, 8], [1, 30])]);
    expect(findings.map((f) => f.id)).toEqual(["print-columns-split"]);
  });

  it("accepts a sheet that continues down the page and a chart that one page holds", () => {
    const pages = [page(1, [1, 8], [1, 40]), page(2, [1, 8], [41, 80])];
    expect(printFindings(model([{ anchor: { c0: 0, r0: 4, c1: 8, r1: 20 } }]), pages).findings).toEqual([]);
    const cut = printFindings(model([{ anchor: { c0: 0, r0: 34, c1: 8, r1: 50 } }]), pages).findings;
    expect(cut.map((f) => f.id)).toEqual(["chart-split"]);
  });

  it("lists every visible sheet, also one that prints on no page, and leaves hidden sheets out", () => {
    const m = model([], [{ name: "Hidden", hidden: true }, { name: "Notes", hidden: false }]);
    expect(printFindings(m, [page(1, [1, 3], [1, 5]), null]).coverage).toEqual([
      { sheet: "Cash flow", pages: [{ page: 1, range: "A1:C5" }] },
      { sheet: "Notes", pages: [] },
    ]);
  });
});

describe("print probe", () => {
  it("marks every printable cell of visible sheets, skips hidden sheets and merged cells, and drops formulas and drawings", async () => {
    const zip = await buildXlsx([
      { name: "Plan", cells: [{ ref: "A1", value: "Title" }, { ref: "B2", formula: "1+1", cached: 2 }, { ref: "C3", value: 5 }] },
      { name: "Secret", cells: grid(4, 3) },
    ]);
    zip.file("xl/workbook.xml", (await zip.file("xl/workbook.xml")!.async("string")).replace('sheetId="2"', 'sheetId="2" state="hidden"'));
    const sheet = await zip.file("xl/worksheets/sheet1.xml")!.async("string");
    zip.file("xl/worksheets/sheet1.xml", sheet.replace("</sheetData>", '</sheetData><mergeCells count="1"><mergeCell ref="A1:C1"/></mergeCells><drawing r:id="rId1"/>'));
    const bytes = await toBytes(zip);
    const probe = (await buildPrintProbe(bytes, await parseWorkbook(bytes)))!;
    expect(probe.cells.map((c) => `${c.sheet}:${c.col},${c.row}`)).toEqual(["0:1,1", "0:1,2", "0:2,2", "0:3,2", "0:1,3", "0:2,3", "0:3,3"]);
    const out = await import("jszip").then((j) => j.default.loadAsync(probe.bytes));
    const xml = await out.file("xl/worksheets/sheet1.xml")!.async("string");
    expect(xml).not.toContain("<f>");
    expect(xml).not.toContain("<drawing");
    expect(await out.file("xl/worksheets/sheet2.xml")!.async("string")).toBe(await zip.file("xl/worksheets/sheet2.xml")!.async("string"));
  });
});

describe.skipIf(!tools)("print coverage (LibreOffice)", () => {
  const run = async (zip: Awaited<ReturnType<typeof buildXlsx>>) => previewFile(await toBytes(zip), { runner: hostRunner() });

  it("maps pages to sheets around a hidden sheet", async () => {
    const zip = await buildXlsx([
      { name: "First", cells: grid(5, 3, "First ") },
      { name: "Secret", cells: grid(5, 3, "Secret ") },
      { name: "Third", cells: grid(5, 3, "Third ") },
    ]);
    zip.file("xl/workbook.xml", (await zip.file("xl/workbook.xml")!.async("string")).replace('sheetId="2"', 'sheetId="2" state="hidden"'));
    const out = await run(zip);
    expect(out.printCoverage).toEqual([
      { sheet: "First", pages: [{ page: 1, range: "A1:C5" }] },
      { sheet: "Third", pages: [{ page: 2, range: "A1:C5" }] },
    ]);
    expect(out.outline[0]).toContain("prints on page 1 (A1:C5)");
  }, 60_000);

  it("follows a print area", async () => {
    const zip = await buildXlsx([{ name: "Data", cells: grid(20, 5) }]);
    zip.file("xl/workbook.xml", (await zip.file("xl/workbook.xml")!.async("string")).replace("</sheets>", "</sheets><definedNames><definedName name=\"_xlnm.Print_Area\" localSheetId=\"0\">Data!$A$1:$B$3</definedName></definedNames>"));
    const out = await run(zip);
    expect(out.printCoverage).toEqual([{ sheet: "Data", pages: [{ page: 1, range: "A1:B3" }] }]);
  }, 60_000);

  it("reads a long sheet that continues down several pages as one page wide", async () => {
    const out = await run(await buildXlsx([{ name: "Long", cells: grid(160, 3) }]));
    const pages = out.printCoverage![0]!.pages;
    expect(pages.length).toBeGreaterThan(1);
    expect(pages.every((p) => /^A\d+:C\d+$/.test(p.range))).toBe(true);
    expect(out.findings.map((f) => f.id)).not.toContain("print-columns-split");
  }, 60_000);

  it("reports a sheet wider than the page", async () => {
    const zip = await buildXlsx([{ name: "Wide", cells: grid(6, 9) }]);
    const xml = await zip.file("xl/worksheets/sheet1.xml")!.async("string");
    zip.file("xl/worksheets/sheet1.xml", xml.replace(/<cols>[\s\S]*?<\/cols>/, '<cols><col min="1" max="9" width="22" customWidth="1"/></cols>'));
    const out = await run(zip);
    expect(out.printCoverage![0]!.pages.length).toBeGreaterThan(1);
    expect(out.findings.find((f) => f.id === "print-columns-split")?.severity).toBe("warning");
  }, 60_000);
});

import { parseRangeRef, parseWorkbookSpec, type WorkbookSpec, type WorkbookSpecInput } from "@vatsonai/office-spec";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { compileWorkbook } from "../src/index";

// Notes go under the sheet's tables, where a chart beside or under the table cut them off or hid them.

const long = "Plan figures come from the budget of March 2026, and actual figures come from the ledger at month end.";
const table = {
  name: "Sales",
  at: "A1",
  columns: [{ header: "Month" }, { header: "Plan", numFmt: "#,##0" }, { header: "Actual", numFmt: "#,##0" }],
  rows: ["Jan", "Feb", "Mar", "Apr", "May", "Jun"].map((m, i) => [m, 1000 + i * 150, 900 + i * 140]),
};
const chart = (anchor: string, over: object = {}) => ({
  type: "column" as const,
  title: "Sales rise each month",
  anchor,
  widthCols: 6,
  heightRows: 15,
  categories: "A2:A7",
  series: [{ name: "Plan", values: "B2:B7" }],
  yAxis: { numFmt: "#,##0" },
  ...over,
});

function parse(sheet: object): WorkbookSpec {
  const r = parseWorkbookSpec({ sheets: [{ name: "S", title: false, tables: [table], ...sheet }] } as WorkbookSpecInput);
  if (!r.ok) throw new Error(JSON.stringify(r.issues));
  return r.spec;
}

async function saved(spec: WorkbookSpec) {
  const zip = await JSZip.loadAsync(await compileWorkbook(spec));
  const read = async (path: string) => (await zip.file(path)?.async("string")) ?? "";
  const sheet = await read("xl/worksheets/sheet1.xml");
  const strings = [...(await read("xl/sharedStrings.xml")).matchAll(/<si>([\s\S]*?)<\/si>/g)].map((m) => [...m[1]!.matchAll(/<t\b[^>]*>([^<]*)<\/t>/g)].map((t) => t[1]).join(""));
  const styles = await read("xl/styles.xml");
  const xfs = [.../<cellXfs[\s\S]*?<\/cellXfs>/.exec(styles)![0].matchAll(/<xf\b[^>]*?(?:\/>|>[\s\S]*?<\/xf>)/g)].map((m) => m[0]);
  /** Row number, wrap and row height of the cell that holds `text`. */
  const find = (text: string) => {
    const cell = [...sheet.matchAll(/<c r="A(\d+)"([^>]*)><v>(\d+)<\/v>/g)].find((m) => /t="s"/.test(m[2]!) && strings[Number(m[3])] === text);
    if (!cell) return undefined;
    const row = new RegExp(`<row r="${cell[1]}"[^>]*>`).exec(sheet)![0];
    return {
      row: Number(cell[1]),
      wrap: /wrapText="1"/.test(xfs[Number(/ s="(\d+)"/.exec(cell[2]!)?.[1] ?? 0)]!),
      height: Number(/\bht="([\d.]+)"/.exec(row)?.[1] ?? 0),
    };
  };
  const charts = [...(await read("xl/drawings/drawing1.xml")).matchAll(/<xdr:from>([\s\S]*?)<\/xdr:from>\s*<xdr:to>([\s\S]*?)<\/xdr:to>/g)].map((m) => {
    const row = (part: string) => Number(/<xdr:row>(\d+)</.exec(part)![1]);
    const off = Number(/<xdr:rowOff>(\d+)</.exec(m[2]!)![1]);
    // First and last row number the chart touches.
    return { first: row(m[1]!) + 1, last: row(m[2]!) + (off > 0 ? 1 : 0) };
  });
  return { find, charts, onePage: /<pageSetup\b/.test(sheet) && !/fitToHeight="0"/.test(sheet), merges: [...sheet.matchAll(/<mergeCell ref="([^"]+)"/g)].map((m) => m[1]) };
}

describe("sheet notes and charts", () => {
  it("wraps a long note over the columns left of a chart beside the table", async () => {
    const { find, merges } = await saved(parse({ notes: [long, "Short note."], charts: [chart("E1")] }));
    const note = find(long)!;
    expect(note).toMatchObject({ row: 9, wrap: true });
    expect(merges).toEqual(["A9:D9"]);
    expect(note.height).toBeGreaterThanOrEqual(2 * 9 * 1.2);
    expect(find("Short note.")).toMatchObject({ row: 10, wrap: false });
  });

  it("puts the notes below a chart that starts right under the table", async () => {
    const { find, charts, merges } = await saved(parse({ notes: [long, "Short note."], charts: [chart("A8")] }));
    expect(charts[0]!.first).toBe(8);
    expect(find(long)!.row).toBeGreaterThan(charts[0]!.last);
    expect(find("Short note.")!.row).toBe(find(long)!.row + 1);
    expect(merges).toEqual([]);
  });

  it("puts the notes below every chart when the free columns are too narrow", async () => {
    const { find, charts } = await saved(parse({ notes: ["x ".repeat(149).trim()], charts: [chart("D1"), chart("A14")], columns: ["A", "B", "C"].map((col) => ({ col, width: 9 })) }));
    expect(charts.map((c) => c.first)).toEqual([1, 14]);
    expect(find("x ".repeat(149).trim())!.row).toBeGreaterThan(charts[1]!.last);
  });

  it("leaves notes on one line when no chart is in their way", async () => {
    for (const charts of [undefined, [chart("E1", { heightRows: 5 })], [chart("A9")], [chart("N1")]]) {
      const { find, merges } = await saved(parse({ notes: [long], charts }));
      expect(find(long)).toMatchObject({ row: 9, wrap: false });
      expect(merges).toEqual([]);
    }
  });

  it("keeps a larger height the spec gives the note's row", async () => {
    const { find } = await saved(parse({ notes: [long], charts: [chart("E1")], rows: [{ row: 9, height: 60 }] }));
    expect(find(long)!.height).toBe(60);
  });

  describe("notes wider than the printed page", () => {
    const wide = { name: "Wide", at: "A1", columns: Array.from({ length: 16 }, (_, i) => ({ header: `Col ${i + 1}`, width: 12 })), rows: [Array(16).fill(5)] };
    const longer = `${long} Returns are booked in the month of the return and not in the month of the sale. Figures for June are preliminary and can change when the last invoices arrive.`;
    const lastCol = (merges: (string | undefined)[]) => parseRangeRef(merges[0]!)!.end.col + 1;

    it("wraps the note over the page width instead of shrinking the print", async () => {
      const { find, merges } = await saved(parse({ notes: [longer, "Short note."] }));
      expect(find(longer)).toMatchObject({ row: 9, wrap: true });
      expect(find(longer)!.height).toBeGreaterThanOrEqual(3 * 9 * 1.2);
      expect(find("Short note.")).toMatchObject({ row: 10, wrap: false });
      // Portrait Letter is 681 px wide between the margins: the table (260 px) and six default columns.
      expect(merges).toHaveLength(1);
      expect(lastCol(merges)).toBe(9);
    });

    it("uses the landscape page when a chart makes the sheet that wide", async () => {
      const { find, merges } = await saved(parse({ notes: [longer], charts: [chart("E1", { heightRows: 5, widthCols: 8 })] }));
      expect(find(longer)).toMatchObject({ row: 9, wrap: true });
      // Landscape is 921 px: the table and ten default columns.
      expect(lastCol(merges)).toBe(13);
    });

    it("uses the sheet's width when its tables are wider than the page", async () => {
      const { find, merges } = await saved(parse({ tables: [wide], notes: [longer] }));
      expect(find(longer)).toMatchObject({ row: 4, wrap: true });
      expect(merges).toEqual(["A4:P4"]);
    });

    it("stays on one page when a sheet is too wide to fit and spans pages", async () => {
      const { merges } = await saved(parse({ tables: [wide], notes: [longer], print: { fitWidth: false } }));
      expect(lastCol(merges)).toBe(10);
    });

    it("stops at a chart that is closer than the page edge", async () => {
      const { merges } = await saved(parse({ notes: [longer], charts: [chart("H1")] }));
      expect(merges).toEqual(["A9:G9"]);
    });
  });

  describe("notes at the end of a full page", () => {
    // Letter holds 45 default rows between the margins.
    const rows = (n: number) => ({ ...table, rows: Array.from({ length: n }, (_, i) => [`Item ${i + 1}`, 100 + i, 90 + i]) });
    const short = ["Source: sales ledger.", "Units are counted at dispatch.", "Returns are not included."];
    const onePage = async (sheet: object) => (await saved(parse(sheet))).onePage;

    it("fits the sheet onto one page when only its notes would go to the next", async () => {
      expect(await onePage({ tables: [rows(43)] })).toBe(false);
      expect(await onePage({ tables: [rows(43)], notes: short })).toBe(true);
    });

    it("leaves a sheet alone when its notes still fit on the page", async () => {
      expect(await onePage({ tables: [rows(38)], notes: short })).toBe(false);
    });

    it("counts every line of a wrapped note", async () => {
      const text = `${long} ${long} ${long} ${long}`.slice(0, 300);
      expect(await onePage({ tables: [rows(42)], notes: ["Short note."] })).toBe(false);
      expect(await onePage({ tables: [rows(42)], notes: [text] })).toBe(true);
    });

    it("counts the room notes make above a chart below them", async () => {
      const sheet = { tables: [rows(26)], charts: [chart("A29", { heightRows: 16 })] };
      expect(await onePage(sheet)).toBe(false);
      expect(await onePage({ ...sheet, notes: short })).toBe(true);
    });

    it("does not squeeze a sheet that needs two pages anyway", async () => {
      expect(await onePage({ tables: [rows(70)], notes: short })).toBe(false);
    });
  });
});

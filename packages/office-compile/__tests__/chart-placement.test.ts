import { parseWorkbookSpec, type WorkbookSpec, type WorkbookSpecInput } from "@vatsonai/office-spec";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { compileWorkbook, reviewWorkbookSpec } from "../src/index";

// A chart is sized in standard 64 x 20 px cells, but the sheet's own rows and
// columns are often smaller: a chart that says 12 rows covered 14 rows of a
// 10 pt sheet and hid the totals below it, and nothing reported it.

const months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun"];
const data = months.flatMap((m, i) => [
  { ref: `A${i + 1}`, value: m },
  { ref: `B${i + 1}`, value: 1000 + i * 150 },
]);
const chart = (anchor: string, over: object = {}) => ({
  type: "column" as const,
  title: "Sales rise each month",
  anchor,
  widthCols: 6,
  heightRows: 12,
  categories: "A1:A6",
  series: [{ name: "Sales", values: "B1:B6" }],
  yAxis: { numFmt: "#,##0" },
  ...over,
});

function parse(input: WorkbookSpecInput): WorkbookSpec {
  const r = parseWorkbookSpec(input);
  if (!r.ok) throw new Error(JSON.stringify(r.issues));
  return r.spec;
}

interface Anchor {
  from: { col: number; row: number };
  /** The bottom-right corner; an offset of 0 means the chart ends at that cell's edge. */
  to: { col: number; colOff: number; row: number; rowOff: number };
}

async function anchors(spec: WorkbookSpec): Promise<Anchor[]> {
  const zip = await JSZip.loadAsync(await compileWorkbook(spec));
  const xml = await zip.file("xl/drawings/drawing1.xml")!.async("string");
  return [...xml.matchAll(/<xdr:from>([\s\S]*?)<\/xdr:from>\s*<xdr:to>([\s\S]*?)<\/xdr:to>/g)].map((m) => {
    const n = (part: string, tag: string) => Number(new RegExp(`<xdr:${tag}>(\\d+)<`).exec(part)![1]);
    return {
      from: { col: n(m[1]!, "col"), row: n(m[1]!, "row") },
      to: { col: n(m[2]!, "col"), colOff: n(m[2]!, "colOff"), row: n(m[2]!, "row"), rowOff: n(m[2]!, "rowOff") },
    };
  });
}

const overlaps = (spec: WorkbookSpec) => reviewWorkbookSpec(spec).filter((f) => f.rule === "W8" && /covers|overlaps/.test(f.message));

describe("chart placement on the sheet's real rows and columns", () => {
  const small = { name: "Arial", size: 10 };

  it("ends a 12-row chart above the totals 12 rows down in a 10 pt sheet", async () => {
    const spec = parse({ font: small, sheets: [{ name: "S", title: false, cells: [...data, { ref: "A21", value: "Total" }, { ref: "B21", formula: "SUM(B1:B6)" }], charts: [chart("A9")] }] });
    const [a] = await anchors(spec);
    // Row 21 is index 20: the chart may touch its top edge, not enter it.
    expect(a!.to.row + (a!.to.rowOff > 0 ? 1 : 0)).toBeLessThanOrEqual(20);
    expect(overlaps(spec)).toEqual([]);
  });

  it("keeps two charts stacked 12 rows apart from overlapping in a 10 pt sheet", async () => {
    const spec = parse({ font: small, sheets: [{ name: "S", title: false, cells: data, charts: [chart("A9"), chart("A21")] }] });
    const [a, b] = await anchors(spec);
    expect(a!.to.row + (a!.to.rowOff > 0 ? 1 : 0)).toBeLessThanOrEqual(b!.from.row);
    expect(overlaps(spec)).toEqual([]);
  });

  it("keeps the full size when nothing is in the way", async () => {
    const [a] = await anchors(parse({ font: small, sheets: [{ name: "S", title: false, cells: data, charts: [chart("A9")] }] }));
    // 240 px over 17 px rows: 14 rows and 2 px.
    expect(a!.to).toMatchObject({ row: 22, rowOff: 2 * 9525 });
  });

  it("reports the cells a chart hides when narrow columns would squeeze it too much", async () => {
    // Six columns of 33 px hold 198 px of a 384 px chart, which runs over column L.
    const notes = Array.from({ length: 8 }, (_, i) => ({ ref: `L${i + 1}`, value: `Note ${i + 1}` }));
    const spec = parse({ sheets: [{ name: "S", title: false, columns: ["E", "F", "G", "H", "I", "J"].map((col) => ({ col, width: 4 })), cells: [...data, ...notes], charts: [chart("E1")] }] });
    const [a] = await anchors(spec);
    expect(a!.to.col).toBe(12);
    expect(overlaps(spec)).toMatchObject([{ path: "sheets[0].charts[0].anchor", message: expect.stringContaining("covers 8 filled cells") }]);
  });

  it("does not report cells the chart stops short of because the columns are wide", async () => {
    const spec = parse({ sheets: [{ name: "S", title: false, columns: ["D", "E"].map((col) => ({ col, width: 40 })), cells: [...data, { ref: "H1", value: "Note" }], charts: [chart("D1")] }] });
    const [a] = await anchors(spec);
    expect(a!.to.col).toBe(4);
    expect(overlaps(spec)).toEqual([]);
  });

  describe("with hidden columns", () => {
    const hide = (...cols: string[]) => cols.map((col) => ({ col, hidden: true }));

    it("keeps the chart's full width past the columns that are hidden under it", async () => {
      const spec = parse({ sheets: [{ name: "S", title: false, columns: hide("F", "G", "H"), cells: data, charts: [chart("E1")] }] });
      const [a] = await anchors(spec);
      // Six visible 64 px columns from E, with F to H taking no room: E, I, J, K, L, M.
      expect(a).toMatchObject({ from: { col: 4 }, to: { col: 13, colOff: 0 } });
    });

    it("starts a chart anchored on a hidden column at the next visible one", async () => {
      const spec = parse({ sheets: [{ name: "S", title: false, columns: hide("E", "F"), cells: data, charts: [chart("E1")] }] });
      const [a] = await anchors(spec);
      expect(a).toMatchObject({ from: { col: 6 }, to: { col: 12, colOff: 0 } });
    });

    it("keeps each hidden column's own width for when it is shown again", async () => {
      const spec = parse({ sheets: [{ name: "S", title: false, columns: [{ col: "F", hidden: true }, { col: "G", hidden: true, width: 30 }, { col: "H", width: 30 }], cells: data, charts: [chart("E1")] }] });
      const zip = await JSZip.loadAsync(await compileWorkbook(spec));
      const xml = await zip.file("xl/worksheets/sheet1.xml")!.async("string");
      expect(xml).toMatch(/<col min="6" max="6" width="9.28515625"[^>]*hidden="1"/);
      expect(xml).toMatch(/<col min="7" max="7" width="30.7109375"[^>]*hidden="1"/);
      expect(/<col min="8" max="8" width="30.7109375"[^>]*>/.exec(xml)![0]).not.toContain("hidden");
    });

    it("reports visible cells under the chart, not hidden ones", async () => {
      const helpers = ["F", "G", "H"].map((c) => ({ ref: `${c}1`, value: 1 }));
      const sheet = { name: "S", title: false as const, columns: hide("F", "G", "H"), charts: [chart("E1")] };
      expect(overlaps(parse({ sheets: [{ ...sheet, cells: [...data, ...helpers] }] }))).toEqual([]);
      // K is the fourth visible column from E; nothing but the real reach of the chart finds it.
      expect(overlaps(parse({ sheets: [{ ...sheet, cells: [...data, { ref: "K1", value: "Note" }] }] }))).toHaveLength(1);
    });

    it("does not count a table whose columns under the chart are hidden", async () => {
      const table = { at: "D1", columns: ["K", "L", "M"].map((header) => ({ header })), rows: [["x", 1, 2]] };
      const sheet = { name: "S", title: false as const, cells: data, tables: [table], charts: [chart("E1")] };
      expect(overlaps(parse({ sheets: [{ ...sheet, columns: hide("E", "F") }] }))).toEqual([]);
      expect(overlaps(parse({ sheets: [{ ...sheet, columns: hide("F") }] }))).toHaveLength(1);
    });
  });
});

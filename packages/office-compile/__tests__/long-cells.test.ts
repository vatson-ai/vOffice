import { parseRangeRef, parseWorkbookSpec, type WorkbookSpecInput } from "@vatsonai/office-spec";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { compileWorkbook } from "../src/index";

// A text cell longer than the page ran on one line, and the whole sheet printed tiny to fit it.

const long =
  "Plan figures come from the budget of March 2026, and actual figures come from the ledger at month end. Returns are booked in the month of the return and not in the month of the sale. Figures for June are preliminary and can change when the last invoices arrive.";
const table = {
  name: "Sales",
  at: "A3",
  columns: [{ header: "Month" }, { header: "Plan", numFmt: "#,##0" }],
  rows: ["Jan", "Feb", "Mar", "Apr"].map((m, i) => [m, 1000 + i * 150]),
};
const chart = { type: "column", title: "Plan rises", anchor: "D1", widthCols: 6, heightRows: 12, categories: "A4:A7", series: [{ name: "Plan", values: "B4:B7" }], yAxis: { numFmt: "#,##0" } };

async function saved(sheet: object) {
  const r = parseWorkbookSpec({ sheets: [{ name: "S", title: false, ...sheet }] } as WorkbookSpecInput);
  if (!r.ok) throw new Error(JSON.stringify(r.issues));
  const zip = await JSZip.loadAsync(await compileWorkbook(r.spec));
  const xml = await zip.file("xl/worksheets/sheet1.xml")!.async("string");
  const styles = await zip.file("xl/styles.xml")!.async("string");
  const xfs = [.../<cellXfs[\s\S]*?<\/cellXfs>/.exec(styles)![0].matchAll(/<xf\b[^>]*?(?:\/>|>[\s\S]*?<\/xf>)/g)].map((m) => m[0]);
  return {
    merges: [...xml.matchAll(/<mergeCell ref="([^"]+)"/g)].map((m) => m[1]!),
    wrap: (ref: string) => /wrapText="1"/.test(xfs[Number(new RegExp(`<c r="${ref}"[^>]* s="(\\d+)"`).exec(xml)?.[1] ?? 0)]!),
    height: (row: number) => Number(/\bht="([\d.]+)"/.exec(new RegExp(`<row r="${row}"[^>]*>`).exec(xml)?.[0] ?? "")?.[1] ?? 0),
  };
}

const lastCol = (merge: string) => parseRangeRef(merge)!.end.col;

describe("text cells longer than the printed page", () => {
  it("wraps a text alone in its row over the page width", async () => {
    const s = await saved({ cells: [{ ref: "A1", value: long }], tables: [table] });
    expect(s.wrap("A1")).toBe(true);
    expect(s.merges).toHaveLength(1);
    expect(s.merges[0]).toMatch(/^A1:/);
    expect(lastCol(s.merges[0]!)).toBeGreaterThan(2);
    expect(s.height(1)).toBeGreaterThanOrEqual(2 * 11 * 1.2);
  });

  it("stops at a chart beside the text", async () => {
    const s = await saved({ cells: [{ ref: "A1", value: long }], tables: [table], charts: [chart] });
    expect(s.merges).toEqual(["A1:C1"]);
    expect(s.wrap("A1")).toBe(true);
  });

  it("wraps a remark in its own column when its row holds other cells", async () => {
    const s = await saved({ cells: [{ ref: "A2", value: "Late supply" }, { ref: "B2", value: "Operations" }, { ref: "C2", value: long }, { ref: "C3", value: "Hedged." }] });
    expect(s.merges).toEqual([]);
    expect(s.wrap("C2")).toBe(true);
    expect(s.wrap("C3")).toBe(false);
    expect(s.height(2)).toBeGreaterThanOrEqual(5 * 11 * 1.2);
  });

  it("does not merge inside a filtered range", async () => {
    const s = await saved({ cells: [{ ref: "A1", value: "Remark" }, { ref: "B1", value: "Owner" }, { ref: "A2", value: long }, { ref: "A3", value: "Short." }, { ref: "B3", value: "Finance" }], autofilter: "A1:B3" });
    expect(s.merges).toEqual([]);
    expect(s.wrap("A2")).toBe(true);
  });

  it("keeps the row within Excel's largest height", async () => {
    const s = await saved({ cells: [{ ref: "A1", value: "Risk" }, { ref: "B1", value: `${long} `.repeat(12).trim() }] });
    expect(s.wrap("B1")).toBe(true);
    expect(s.height(1)).toBeGreaterThan(400);
    expect(s.height(1)).toBeLessThanOrEqual(409);
  });

  it("raises a given row height that the wrapped text does not fit", async () => {
    const s = await saved({ cells: [{ ref: "A1", value: long }], rows: [{ row: 1, height: 16 }] });
    expect(s.height(1)).toBeGreaterThanOrEqual(2 * 11 * 1.2);
  });

  it("leaves titles, aligned texts and texts that fit the page alone", async () => {
    for (const cell of [
      { ref: "A1", value: long.slice(0, 100) },
      { ref: "A1", value: long.slice(0, 120), style: { fontSize: 14, bold: true } },
      { ref: "F1", value: long, style: { align: "right" } },
    ]) {
      const s = await saved({ cells: [cell], tables: [table] });
      expect(s.merges).toEqual([]);
      expect(s.wrap(cell.ref)).toBe(false);
    }
  });
});

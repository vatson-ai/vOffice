import { parseWorkbookSpec, type WorkbookSpecInput } from "@vatsonai/office-spec";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { compileWorkbook } from "../src/index";

// The short cells of a row stood at its bottom edge, beside the last line of a long remark.

const long =
  "Plan figures come from the budget of March 2026, and actual figures come from the ledger at month end. Returns are booked in the month of the return and not in the month of the sale. Figures for June are preliminary and can change when the last invoices arrive.";
const remark = "The supplier moved its dates twice. We ask for a second source before the summer.";
const columns = [{ col: "D", width: 30 }];
const wrap = { wrap: true };

async function alignments(sheet: object) {
  const r = parseWorkbookSpec({ sheets: [{ name: "S", title: false, ...sheet }] } as WorkbookSpecInput);
  if (!r.ok) throw new Error(JSON.stringify(r.issues));
  const zip = await JSZip.loadAsync(await compileWorkbook(r.spec));
  const xml = await zip.file("xl/worksheets/sheet1.xml")!.async("string");
  const styles = await zip.file("xl/styles.xml")!.async("string");
  const xfs = styles.slice(styles.indexOf("<cellXfs"), styles.indexOf("</cellXfs>")).split("<xf ").slice(1);
  return (ref: string) => {
    const xf = xfs[Number(new RegExp(`<c r="${ref}"[^>]* s="(\\d+)"`).exec(xml)?.[1] ?? 0)]!;
    const attr = (name: string) => new RegExp(`\\b${name}="([^"]+)"`).exec(xf.slice(Math.max(0, xf.indexOf("<alignment"))))?.[1];
    return { vertical: attr("vertical") ?? "bottom", horizontal: attr("horizontal"), indent: attr("indent") };
  };
}

async function vertical(sheet: object, refs: string[]) {
  const at = await alignments(sheet);
  return refs.map((ref) => at(ref).vertical);
}

describe("rows with a wrapped remark", () => {
  it("starts every cell at the top when the compiler wraps the remark", async () => {
    const cells = [{ ref: "A2", value: "Late supply" }, { ref: "B2", value: 12000 }, { ref: "C2", value: long }, { ref: "A3", value: "Currency" }, { ref: "C3", value: "Hedged." }];
    expect(await vertical({ cells }, ["A2", "B2", "C2", "A3", "C3"])).toEqual(["top", "top", "top", "bottom", "bottom"]);
  });

  it("starts every cell at the top when the spec wraps the remark, and keeps the indent after a figure", async () => {
    const at = await alignments({ columns, cells: [{ ref: "A2", value: 1 }, { ref: "B2", value: "Late supply" }, { ref: "C2", value: 900 }, { ref: "D2", value: remark, style: wrap }] });
    expect(["A2", "B2", "C2", "D2"].map((ref) => at(ref).vertical)).toEqual(["top", "top", "top", "top"]);
    expect(at("D2")).toMatchObject({ horizontal: "left", indent: "1" });
  });

  it("follows a remark set to the top, and leaves a row with another choice alone", async () => {
    const row = (valign: string) => ({ columns, cells: [{ ref: "A2", value: "Rent" }, { ref: "D2", value: remark, style: { ...wrap, valign } }] });
    expect(await vertical(row("top"), ["A2", "D2"])).toEqual(["top", "top"]);
    expect(await vertical(row("middle"), ["A2", "D2"])).toEqual(["bottom", "center"]);
    expect(await vertical(row("bottom"), ["A2", "D2"])).toEqual(["bottom", "bottom"]);
  });

  it("keeps figures on the last line of a wrapped label, and column headers at the bottom", async () => {
    const cells = [
      { ref: "A1", value: "Line", role: "header" }, { ref: "B1", value: "Plan", role: "header" }, { ref: "D1", value: remark, role: "header", style: wrap },
      { ref: "A2", value: remark, style: wrap }, { ref: "B2", value: 1200 }, { ref: "C2", formula: "B2*2" },
    ];
    expect(await vertical({ columns: [{ col: "A", width: 24 }, ...columns], cells }, ["A1", "B1", "D1", "A2", "B2", "C2"])).toEqual(Array(6).fill("bottom"));
  });

  it("keeps a label merged over several rows as it is", async () => {
    const cells = [{ ref: "A2", value: "Group" }, { ref: "B2", value: "Rent" }, { ref: "D2", value: remark, style: wrap }, { ref: "B3", value: "Staff" }];
    expect(await vertical({ columns, merges: ["A2:A3"], cells }, ["A2", "B2", "D2", "B3"])).toEqual(["bottom", "top", "top", "bottom"]);
  });

  it("takes the table cells beside a remark along", async () => {
    const table = { name: "Costs", at: "A1", columns: [{ header: "Item" }, { header: "Cost", numFmt: "#,##0" }], rows: [["Rent", 900], ["Staff", { formula: "B2*2" }]], totalsRow: true };
    const cells = [{ ref: "D3", value: remark, style: wrap }, { ref: "D4", value: remark, style: wrap }];
    expect(await vertical({ columns, tables: [table], cells }, ["A1", "A2", "B2", "A3", "B3", "D3", "A4", "B4", "D4"])).toEqual(["bottom", "bottom", "bottom", "top", "top", "top", "top", "top", "top"]);
  });
});

describe("text right of a formula without a number format", () => {
  it("gets an indent when the formula can only give a number, and its header sits right", async () => {
    const formulas = ["C2+C3", "SUM(C2:C3)", "-ROUND('S'!C2/3,0)", 'SUMIF(A2:A3,"<>x",C2:C3)'];
    for (const formula of formulas) {
      const at = await alignments({ cells: [{ ref: "C1", value: "Plan", role: "header" }, { ref: "C4", formula }, { ref: "D4", value: "Plan figures" }] });
      expect(at("D4"), formula).toMatchObject({ horizontal: "left", indent: "1" });
    }
    const at = await alignments({ cells: [{ ref: "B1", value: "Item", role: "header" }, { ref: "C1", value: "Plan", role: "header" }, { ref: "B2", value: "Rent" }, { ref: "C2", formula: "B5*2" }] });
    expect(at("C1").horizontal).toBe("right");
  });

  it("stays as it is when the formula can give text", async () => {
    for (const formula of ["C2", 'C2&" EUR"', 'IF(C2>1,"High","Low")', "C2>C3", "INDEX(C2:C3,1)"]) {
      const at = await alignments({ cells: [{ ref: "C4", formula }, { ref: "D4", value: "Plan figures" }] });
      expect(at("D4").indent, formula).toBeUndefined();
    }
  });
});

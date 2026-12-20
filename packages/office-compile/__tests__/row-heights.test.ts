import { layoutWorkbookSpec, parseWorkbookSpec, type WorkbookSpec, type WorkbookSpecInput } from "@vatsonai/office-spec";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { compileWorkbook, reviewWorkbookSpec } from "../src/index";

// `rows` gives a row a least height. A row never ends up lower than its own text.

function parse(input: WorkbookSpecInput): WorkbookSpec {
  const r = parseWorkbookSpec(input);
  if (!r.ok) throw new Error(JSON.stringify(r.issues));
  return r.spec;
}

async function saved(spec: WorkbookSpec) {
  const zip = await JSZip.loadAsync(await compileWorkbook(spec));
  const sheet = await zip.file("xl/worksheets/sheet1.xml")!.async("string");
  const heights = new Map<number, number>();
  for (const [tag] of sheet.matchAll(/<row\b[^>]*>/g)) {
    const ht = /\bht="([\d.]+)"/.exec(tag);
    if (ht) heights.set(Number(/\br="(\d+)"/.exec(tag)![1]), Number(ht[1]));
  }
  return { sheet, heights, drawing: await zip.file("xl/drawings/drawing1.xml")?.async("string") };
}

const cells = (n: number) =>
  Array.from({ length: n }, (_, i) => [
    { ref: `A${i + 1}`, value: `Item ${i + 1}` },
    { ref: `B${i + 1}`, value: 100 + i },
  ]).flat();

describe("workbook row heights", () => {
  it("writes the height, also on a row without cells", async () => {
    const { heights } = await saved(parse({ sheets: [{ name: "S", title: false, rows: [{ row: 2, height: 30 }, { row: 6, height: 9 }], cells: cells(3) }] }));
    expect(heights.get(2)).toBe(30);
    expect(heights.get(6)).toBe(9);
    expect(heights.has(1)).toBe(false);
  });

  it("raises a height that would cut wrapped, large or multi-line text", async () => {
    const text = "A long remark that needs several lines in a column this narrow";
    const { heights } = await saved(
      parse({
        sheets: [
          {
            name: "S",
            title: false,
            columns: [{ col: "A", width: 14 }],
            rows: [1, 2, 3, 4].map((row) => ({ row, height: 12 })),
            cells: [
              { ref: "A1", value: text, style: { wrap: true } },
              { ref: "A2", value: "Big", style: { fontSize: 24 } },
              { ref: "A3", value: "one\ntwo\nthree", style: { wrap: true } },
              { ref: "A4", value: "Plain" },
            ],
          },
        ],
      }),
    );
    expect(heights.get(1)).toBeGreaterThanOrEqual(5 * 14);
    expect(heights.get(2)).toBeGreaterThanOrEqual(30);
    expect(heights.get(3)).toBeGreaterThanOrEqual(3 * 14);
    // Raised to the standard 15 pt, which the writer leaves out.
    expect(heights.has(4)).toBe(false);
  });

  it("keeps a wrapped table header whole", async () => {
    const { heights } = await saved(
      parse({ sheets: [{ name: "S", title: false, rows: [{ row: 1, height: 10 }], cells: [], tables: [{ at: "A1", columns: [{ header: "Average monthly cost", width: 10 }, { header: "B" }], rows: [["x", 1]] }] }] }),
    );
    expect(heights.get(1)).toBeGreaterThan(30);
  });

  it("moves heights with their rows when the title row is added", () => {
    const laid = layoutWorkbookSpec(parse({ title: "Plan", sheets: [{ name: "S", rows: [{ row: 2, height: 30 }], cells: cells(3) }] }));
    expect(laid.sheets[0]!.cells.find((c) => c.value === "Item 2")!.ref).toBe("A4");
    expect(laid.sheets[0]!.rows).toEqual([{ row: 4, height: 30 }]);
  });

  it("moves a header row's height with the header", () => {
    const header = ["Line", "Jan", "Feb"].map((value, i) => ({ ref: `${"ABC"[i]}1`, value, role: "header" as const }));
    const laid = layoutWorkbookSpec(
      parse({ sheets: [{ name: "S", title: false, rows: [{ row: 1, height: 32 }], cells: [...header, { ref: "A8", value: "Rent" }, { ref: "B8", value: 1 }, { ref: "C8", value: 2 }] }] }),
    );
    expect(laid.sheets[0]!.cells.find((c) => c.value === "Jan")!.ref).toBe("B7");
    expect(laid.sheets[0]!.rows).toEqual([{ row: 7, height: 32 }]);
  });

  it("keeps the heights of an input sheet that is folded into its reader", () => {
    const laid = layoutWorkbookSpec(
      parse({
        sheets: [
          { name: "Calc", title: false, rows: [{ row: 1, height: 25 }], cells: [{ ref: "A1", value: "Result" }, { ref: "B1", formula: "Inputs!B1*2" }] },
          { name: "Inputs", title: false, rows: [{ row: 1, height: 40 }], cells: [{ ref: "A1", value: "Rate" }, { ref: "B1", value: 5, role: "input" }] },
        ],
      }),
    );
    expect(laid.sheets).toHaveLength(1);
    expect(laid.sheets[0]!.rows).toEqual(expect.arrayContaining([{ row: 1, height: 40 }, { row: 3, height: 25 }]));
    expect(laid.sheets[0]!.rows).toHaveLength(2);
  });

  it("places a chart on the given heights", async () => {
    const spec = parse({
      sheets: [
        {
          name: "S",
          title: false,
          rows: Array.from({ length: 10 }, (_, i) => ({ row: i + 1, height: 30 })),
          cells: [...cells(6), { ref: "D9", value: "Below the chart" }],
          charts: [{ type: "column", anchor: "D1", widthCols: 6, heightRows: 15, categories: "A1:A6", series: [{ values: "B1:B6" }] }],
        },
      ],
    });
    const { drawing } = await saved(spec);
    const to = /<xdr:to>([\s\S]*?)<\/xdr:to>/.exec(drawing!)![1]!;
    // 300 px over 40 px rows: 7.5 rows, clear of D9.
    expect(/<xdr:row>(\d+)</.exec(to)![1]).toBe("7");
    expect(reviewWorkbookSpec(spec).filter((f) => /covers/.test(f.message))).toEqual([]);
  });

  it("fits a sheet that tall rows push just past the page onto one page", async () => {
    const at = (height?: number) => parse({ sheets: [{ name: "S", title: false, ...(height ? { rows: Array.from({ length: 30 }, (_, i) => ({ row: i + 1, height })) } : {}), cells: cells(30) }] });
    expect((await saved(at())).sheet).toMatch(/fitToHeight="0"/);
    // 30 rows of 40 px are 1200 px, on 912 px of Letter.
    expect((await saved(at(30))).sheet).not.toMatch(/fitToHeight="0"/);
  });

  it("refuses a height Excel cannot store", () => {
    expect(parseWorkbookSpec({ sheets: [{ name: "S", cells: [], rows: [{ row: 1, height: 410 }] }] }).ok).toBe(false);
    expect(parseWorkbookSpec({ sheets: [{ name: "S", cells: [], rows: [{ row: 1_048_577, height: 20 }] }] }).ok).toBe(false);
  });
});

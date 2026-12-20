import { buildWorkbook } from "@vatsonai/office-compile";
import { readText } from "@vatsonai/office-read";
import { validatePackage } from "@vatsonai/office-render";
import { EXAMPLE_WORKBOOK_SPEC } from "@vatsonai/office-spec";
import { comparePackages, editWorkbook, outlineWorkbook, type EditResult, type EditSuccess } from "../src/index";
import { OfficePackage } from "../src/package";
import { handWorkbook, tools } from "./fixtures";

const withLibreOffice = it.skipIf(!tools);

function ok(r: EditResult): EditSuccess & { bytes: Uint8Array } {
  if (!r.ok) throw new Error(`${r.error} | candidates: ${r.candidates.join("; ")}`);
  return r as EditSuccess & { bytes: Uint8Array };
}

const part = (bytes: Uint8Array, name: string) => new OfficePackage(bytes).need(name);

describe("editWorkbook on a hand-written workbook", () => {
  const src = handWorkbook();

  it("sets a value by header and row label and leaves every other part byte-identical", async () => {
    const r = ok(await editWorkbook(src, { ops: [{ op: "set_cell", sheet: "Data", column: "Sales", row: "East", value: 95 }], recalc: "never" }, { tools: null }));
    expect(r.changes[0]).toContain("'Data'!B5");
    const cmp = comparePackages(src, r.bytes);
    // The sheet changes; workbook.xml gets fullCalcOnLoad; calcChain goes.
    // The chart over the edited range gets the new value in its cache.
    expect(cmp.changed.sort()).toEqual(["[Content_Types].xml", "xl/_rels/workbook.xml.rels", "xl/charts/chart1.xml", "xl/workbook.xml", "xl/worksheets/sheet1.xml"]);
    expect(part(r.bytes, "xl/charts/chart1.xml")).toContain('<c:pt idx="2"><c:v>95</c:v></c:pt>');
    expect(cmp.removed).toEqual(["xl/calcChain.xml"]);
    expect(cmp.identical).toContain("xl/styles.xml");
    expect(cmp.identical).toContain("xl/worksheets/sheet2.xml");
    expect(cmp.identical).toContain("xl/drawings/drawing1.xml");
    expect(cmp.recompressed).toEqual([]);
    const sheet = part(r.bytes, "xl/worksheets/sheet1.xml");
    expect(sheet).toContain('<c r="B5" s="2"><v>95</v></c>');
    // Outside the cell the sheet XML is the same text.
    expect(sheet.replace('<c r="B5" s="2"><v>95</v></c>', "")).toBe(part(src, "xl/worksheets/sheet1.xml").replace('<c r="B5" s="2"><v>90</v></c>', ""));
    expect(part(r.bytes, "xl/workbook.xml")).toContain('fullCalcOnLoad="1"');
    expect((await validatePackage(r.bytes, "xlsx")).issues).toEqual([]);
  });

  it("finds a label written in rich text runs", async () => {
    const r = ok(await editWorkbook(src, { ops: [{ op: "set_cell", sheet: "Data", column: "cost", row: "south", value: 71 }], recalc: "never" }, { tools: null }));
    expect(part(r.bytes, "xl/worksheets/sheet1.xml")).toContain('<c r="C4" s="2"><v>71</v></c>');
  });

  it("writes a value that starts with = as text and refuses a formula that links to another program", async () => {
    const r = ok(await editWorkbook(src, { ops: [{ op: "set_cell", sheet: "Summary", ref: "A5", value: "=cmd|' /C calc'!A0" }], recalc: "never" }, { tools: null }));
    const s2 = part(r.bytes, "xl/worksheets/sheet2.xml");
    expect(s2).toMatch(/<c r="A5" t="s"><v>\d+<\/v><\/c>/);
    expect(s2).not.toContain("<f>cmd");
    const dde = await editWorkbook(src, { ops: [{ op: "set_cell", sheet: "Summary", ref: "A6", formula: "=cmd|' /C calc'!A0" }], recalc: "never" }, { tools: null });
    expect(dde).toMatchObject({ ok: false, error: expect.stringContaining("another program") });
    expect(ok(await editWorkbook(src, { ops: [{ op: "set_cell", sheet: "Summary", ref: "A6", formula: '="a|b"' }], recalc: "never" }, { tools: null })).bytes.length).toBeGreaterThan(0);
    expect(ok(await editWorkbook(src, { ops: [{ op: "set_cell", sheet: "Summary", ref: "A7", formula: "='Q1|Q2'!A1" }], recalc: "never" }, { tools: null })).bytes.length).toBeGreaterThan(0);
  });

  it("writes formulas, text, dates and styles", async () => {
    const r = ok(
      await editWorkbook(
        src,
        {
          ops: [
            { op: "set_cell", sheet: "Summary", ref: "A5", value: "Checked on" },
            { op: "set_cell", sheet: "Summary", ref: "B5", value: "2026-11-20" },
            { op: "set_cell", sheet: "Summary", ref: "B6", formula: "=Data!B7-Data!C7", style: { bold: true, numberFormat: "#,##0.00", fill: "#FFF2CC" } },
          ],
          recalc: "never",
        },
        { tools: null },
      ),
    );
    const s2 = part(r.bytes, "xl/worksheets/sheet2.xml");
    expect(s2).toMatch(/<c r="A5" t="s"><v>9<\/v><\/c>/);
    expect(s2).toMatch(/<c r="B5" s="\d+"><v>46346<\/v><\/c>/);
    expect(s2).toMatch(/<c r="B6" s="\d+"><f>Data!B7-Data!C7<\/f><\/c>/);
    expect(part(r.bytes, "xl/sharedStrings.xml")).toContain("<t>Checked on</t>");
    const styles = part(r.bytes, "xl/styles.xml");
    expect(styles).toContain('formatCode="yyyy-mm-dd"');
    expect(styles).toContain('<fgColor rgb="FFFFF2CC"/>');
    expect((await validatePackage(r.bytes, "xlsx")).issues).toEqual([]);
  });

  it("inserts rows and shifts formulas, shared formulas, names, merges, tables, charts, comments", async () => {
    const r = ok(
      await editWorkbook(src, { ops: [{ op: "insert_rows", sheet: "Data", after: "East", values: [["Central", 50, 30]] }], recalc: "never" }, { tools: null }),
    );
    const s1 = part(r.bytes, "xl/worksheets/sheet1.xml");
    // The new row 6 has the values and the formats of row 5.
    expect(s1).toContain('<row r="6" spans="1:5"><c r="A6" t="s"><v>9</v></c><c r="B6" s="2"><v>50</v></c><c r="C6" s="2"><v>30</v></c><c r="D6" s="2"><f>B6-C6</f></c></row>');
    // Shared formulas were written out and moved; totals grew.
    expect(s1).toContain('<c r="D7" s="2"><f>B7-C7</f>');
    expect(s1).toContain("<f>SUM(B3:B7)</f>");
    expect(s1).toContain('<c r="B9"><f>B8*Rate</f>');
    expect(s1).toContain('<dimension ref="A1:E9"/>');
    expect(s1).toContain('sqref="D3:D7"');
    expect(s1).toContain('<mergeCell ref="A1:C1"/>');
    expect(part(r.bytes, "xl/worksheets/sheet2.xml")).toContain("<f>SUM(Data!B3:B7)</f>");
    expect(part(r.bytes, "xl/worksheets/sheet2.xml")).toContain("<f>Data!B7</f>");
    expect(part(r.bytes, "xl/workbook.xml")).toContain("<definedName name=\"Sales\">Data!$B$3:$B$7</definedName>");
    expect(part(r.bytes, "xl/tables/table1.xml")).toContain('ref="A2:D7"');
    expect(part(r.bytes, "xl/charts/chart1.xml")).toContain("<c:f>Data!$B$3:$B$7</c:f>");
    expect(part(r.bytes, "xl/comments1.xml")).toContain('ref="B5"');
    expect((await validatePackage(r.bytes, "xlsx")).issues).toEqual([]);
  });

  it("a line added after the last line joins the block: the total, table, chart and names take it in", async () => {
    const r = ok(await editWorkbook(src, { ops: [{ op: "insert_rows", sheet: "Data", after: "West", values: [["Central", 50, 30]] }], recalc: "never" }, { tools: null }));
    const s1 = part(r.bytes, "xl/worksheets/sheet1.xml");
    // The total moved to row 8 and adds up rows 3-7.
    expect(s1).toContain('<c r="B8" s="2"><f>SUM(B3:B7)</f>');
    expect(s1).toContain('<c r="D8" s="2"><f>SUM(D3:D7)</f>');
    expect(s1).toContain('<c r="D7" s="2"><f>B7-C7</f>');
    expect(s1).toContain('sqref="D3:D7"');
    // The merged title does not grow.
    expect(s1).toContain('<mergeCell ref="A1:C1"/>');
    expect(part(r.bytes, "xl/worksheets/sheet2.xml")).toContain("<f>SUM(Data!B3:B7)</f>");
    // A single-cell ref to the old last line stays on it.
    expect(part(r.bytes, "xl/worksheets/sheet2.xml")).toContain("<f>Data!B6</f>");
    expect(part(r.bytes, "xl/workbook.xml")).toContain('<definedName name="Sales">Data!$B$3:$B$7</definedName>');
    expect(part(r.bytes, "xl/tables/table1.xml")).toContain('ref="A2:D7"');
    expect(part(r.bytes, "xl/charts/chart1.xml")).toContain("<c:f>Data!$B$3:$B$7</c:f>");
    expect(r.changes[0]).toContain("now take in the new rows");
    expect(r.warnings.join(" ")).not.toContain("leave the new rows out");
    expect((await validatePackage(r.bytes, "xlsx")).issues).toEqual([]);
  });

  it("a line added before the total row joins the block too", async () => {
    const r = ok(await editWorkbook(src, { ops: [{ op: "insert_rows", sheet: "Data", before: 7, count: 2 }], recalc: "never" }, { tools: null }));
    expect(part(r.bytes, "xl/worksheets/sheet1.xml")).toContain("<f>SUM(B3:B8)</f>");
  });

  it("keeps a page break above the row it stands over", async () => {
    const pkg = new OfficePackage(src);
    const name = "xl/worksheets/sheet1.xml";
    pkg.write(name, pkg.need(name).replace("<drawing ", '<rowBreaks count="1" manualBreakCount="1"><brk id="10" max="16383" man="1"/></rowBreaks><drawing '));
    const withBreak = pkg.save().bytes;
    const breakAfter = async (op: object) => {
      const r = ok(await editWorkbook(withBreak, { ops: [{ sheet: "Data", ...op }], recalc: "never" } as Parameters<typeof editWorkbook>[1], { tools: null }));
      return /<brk id="(\d+)"/.exec(part(r.bytes, name))?.[1];
    };
    // Row 11 starts the page: it can hold a chart, with an empty row 10 above it.
    expect(await breakAfter({ op: "delete_rows", row: 10 })).toBe("9");
    expect(await breakAfter({ op: "delete_rows", row: 11 })).toBeUndefined();
    expect(await breakAfter({ op: "insert_rows", before: 11, count: 2 })).toBe("12");
    expect(await breakAfter({ op: "insert_rows", before: 5, count: 1 })).toBe("11");
  });

  it("a running sum keeps to its own rows when the block grows", async () => {
    const pkg = new OfficePackage(src);
    const xml = pkg.need("xl/worksheets/sheet1.xml");
    pkg.write("xl/worksheets/sheet1.xml", xml.replace('<c r="D6" s="2"><f t="shared" si="0"/><v>10</v></c>', '<c r="D6" s="2"><f t="shared" si="0"/><v>10</v></c><c r="E6"><f>SUM($B$3:B6)</f><v>370</v></c>'));
    const withRunning = pkg.save().bytes;
    const r = ok(await editWorkbook(withRunning, { ops: [{ op: "insert_rows", sheet: "Data", after: "West" }], recalc: "never" }, { tools: null }));
    const s1 = part(r.bytes, "xl/worksheets/sheet1.xml");
    expect(s1).toContain('<c r="E6"><f>SUM($B$3:B6)</f>');
    // Filled down into the new row, it reads up to its own row.
    expect(s1).toContain("<f>SUM($B$3:B7)</f><");
    expect(s1).toContain("<f>SUM(B3:B7)</f>");
  });

  it("without a total under the new rows, names the formulas that leave them out", async () => {
    const pkg = new OfficePackage(src);
    // No total row: row 7 holds only a note.
    pkg.write("xl/worksheets/sheet1.xml", pkg.need("xl/worksheets/sheet1.xml").replace(/<row r="7"[\s\S]*?<\/row>/, '<row r="7" spans="1:5"><c r="A7" t="inlineStr"><is><t>Note</t></is></c></row>'));
    pkg.write("xl/tables/table1.xml", pkg.need("xl/tables/table1.xml").replace('totalsRowShown="0"', 'totalsRowShown="1" totalsRowCount="1"'));
    const r = ok(await editWorkbook(pkg.save().bytes, { ops: [{ op: "insert_rows", sheet: "Data", after: "West" }], recalc: "never" }, { tools: null }));
    expect(part(r.bytes, "xl/worksheets/sheet2.xml")).toContain("<f>SUM(Data!B3:B6)</f>");
    expect(r.warnings.join(" ")).toContain("'Summary'!B1 =SUM(Data!B3:B6)");
    expect(r.warnings.join(" ")).toContain("set_cell");
  });

  it("set_range writes a block of values and formulas from a top-left cell", async () => {
    const r = ok(await editWorkbook(src, { ops: [{ op: "set_range", sheet: "Summary", ref: "D1", values: [["Plan", 400], ["Gap", { formula: "=E1-B1" }]] }], recalc: "never" }, { tools: null }));
    const s2 = part(r.bytes, "xl/worksheets/sheet2.xml");
    expect(s2).toContain('<c r="E1"><v>400</v></c>');
    expect(s2).toContain('<c r="E2"><f>E1-B1</f></c>');
    expect(r.changes[0]).toContain("'Summary'!D1:E2: 4 cells written");
  });

  it("set_column_width splits a column range and adds the columns it did not cover", async () => {
    const r = ok(await editWorkbook(src, { ops: [{ op: "set_column_width", sheet: "Data", columns: "A:C", width: 20 }], recalc: "never" }, { tools: null }));
    const s1 = part(r.bytes, "xl/worksheets/sheet1.xml");
    expect(s1).toContain('<cols><col min="1" max="1" width="20" customWidth="1"/><col min="2" max="3" width="20" customWidth="1"/></cols>');
    const one = ok(await editWorkbook(src, { ops: [{ op: "set_column_width", sheet: "Summary", columns: "B", width: 12.5 }], recalc: "never" }, { tools: null }));
    expect(part(one.bytes, "xl/worksheets/sheet2.xml")).toMatch(/<dimension ref="A1:B3"\/><cols><col min="2" max="2" width="12.5" customWidth="1"\/><\/cols><sheetData>/);
    expect((await validatePackage(one.bytes, "xlsx")).issues).toEqual([]);
  });

  it("delete_sheet removes the sheet and its parts; formulas and names that read it are named", async () => {
    const r = ok(await editWorkbook(src, { ops: [{ op: "delete_sheet", sheet: "Data" }], recalc: "never" }, { tools: null }));
    const pkg = new OfficePackage(r.bytes);
    expect(pkg.need("xl/workbook.xml")).not.toContain('name="Data"');
    expect(pkg.has("xl/worksheets/sheet1.xml")).toBe(false);
    expect(pkg.has("xl/tables/table1.xml")).toBe(false);
    expect(pkg.has("xl/charts/chart1.xml")).toBe(false);
    expect(pkg.need("xl/workbook.xml")).not.toContain("definedName");
    expect(pkg.need("xl/worksheets/sheet2.xml")).toContain("<f>SUM(#REF!)</f>");
    expect(r.warnings.join(" ")).toContain("Names that pointed at sheet 'Data' were removed: Rate, Sales");
    expect(r.warnings.join(" ")).toContain("now show #REF!");
    expect((await validatePackage(r.bytes, "xlsx")).issues).toEqual([]);
    const last = await editWorkbook(r.bytes, { ops: [{ op: "delete_sheet", sheet: "Summary" }], recalc: "never" }, { tools: null });
    expect(last).toMatchObject({ ok: false, error: expect.stringContaining("at least one visible sheet") });
  });

  it("inserting below the data leaves the comment on the row above in place but moves one below", async () => {
    const r = ok(await editWorkbook(src, { ops: [{ op: "insert_rows", sheet: "Data", before: 4, count: 2 }], recalc: "never" }, { tools: null }));
    expect(part(r.bytes, "xl/comments1.xml")).toContain('ref="B7"');
    expect(part(r.bytes, "xl/drawings/vmlDrawing1.vml")).toContain("<x:Row>6</x:Row>");
    expect(part(r.bytes, "xl/drawings/drawing1.xml")).toContain("<xdr:row>17</xdr:row>");
  });

  it("deletes rows: ranges shrink, refs into the rows become #REF!", async () => {
    const r = ok(await editWorkbook(src, { ops: [{ op: "delete_rows", sheet: "Data", row: "West" }], recalc: "never" }, { tools: null }));
    const s1 = part(r.bytes, "xl/worksheets/sheet1.xml");
    expect(s1).not.toContain("<v>8</v></c><c r=\"B6\"");
    expect(s1).toContain("<f>SUM(B3:B5)</f>");
    expect(part(r.bytes, "xl/worksheets/sheet2.xml")).toContain("<f>#REF!</f>");
    expect(part(r.bytes, "xl/tables/table1.xml")).toContain('ref="A2:D5"');
    expect(r.warnings.join(" ")).toContain("#REF!");
  });

  it("refuses to delete a table header row", async () => {
    const r = await editWorkbook(src, { ops: [{ op: "delete_rows", sheet: "Data", row: 2 }] }, { tools: null });
    expect(r.ok).toBe(false);
    if (!r.ok) expect(r.error).toContain('header row of table "Regions"');
  });

  it("renames a sheet everywhere it is named", async () => {
    const r = ok(await editWorkbook(src, { ops: [{ op: "rename_sheet", sheet: "Data", to: "Sales data" }], recalc: "never" }, { tools: null }));
    expect(part(r.bytes, "xl/workbook.xml")).toContain('<sheet name="Sales data"');
    expect(part(r.bytes, "xl/workbook.xml")).toContain("'Sales data'!$B$3:$B$6");
    expect(part(r.bytes, "xl/worksheets/sheet2.xml")).toContain("<f>SUM('Sales data'!B3:B6)</f>");
    expect(part(r.bytes, "xl/worksheets/sheet2.xml")).toContain("location=\"'Sales data'!A6\"");
    expect(part(r.bytes, "xl/charts/chart1.xml")).toContain("<c:f>'Sales data'!$B$3:$B$6</c:f>");
    expect(part(r.bytes, "docProps/app.xml")).toContain("<vt:lpstr>Sales data</vt:lpstr>");
  });

  it("adds a sheet from a WorkbookSpec sheet with its own styles and strings", async () => {
    const r = ok(
      await editWorkbook(
        src,
        {
          ops: [
            {
              op: "add_sheet",
              position: 2,
              sheet: {
                name: "Forecast",
                cells: [
                  { ref: "A1", value: "Next year", style: { bold: true } },
                  { ref: "A2", value: "Growth", role: "label" },
                  { ref: "B2", value: 0.05, role: "input", style: { numFmt: "0.0%" } },
                  { ref: "A3", value: "Sales", role: "label" },
                  { ref: "B3", formula: "SUM(Data!B3:B6)*(1+B2)", role: "calc", style: { numFmt: "#,##0" } },
                ],
              },
            },
          ],
          recalc: "never",
        },
        { tools: null },
      ),
    );
    const book = await readText(r.bytes, { kind: "xlsx" });
    expect(book.text).toMatch(/\[Sheet: Data\][\s\S]*\[Sheet: Forecast\][\s\S]*\[Sheet: Summary\]/);
    expect(book.text).toContain("Growth");
    const wb = part(r.bytes, "xl/workbook.xml");
    expect(wb).toMatch(/<sheet name="Data"[^>]*\/><sheet name="Forecast" sheetId="3"/);
    // The print area of Data keeps localSheetId 0; nothing else moved.
    expect(wb).toContain('localSheetId="0"');
    expect((await validatePackage(r.bytes, "xlsx")).issues).toEqual([]);
  });

  it("names the anchor it could not find and lists candidates", async () => {
    const r = await editWorkbook(src, { ops: [{ op: "set_cell", sheet: "Data", column: "Sales", row: "Eastt", value: 1 }] }, { tools: null });
    expect(r.ok).toBe(false);
    if (r.ok) return;
    expect(r.op).toBe(1);
    expect(r.error).toContain('No row labelled "Eastt"');
    expect(r.candidates[0]).toBe("East");
    const s = await editWorkbook(src, { ops: [{ op: "set_cell", sheet: "Dta", ref: "A1", value: 1 }] }, { tools: null });
    expect(!s.ok && s.candidates).toEqual(["Data", "Summary"]);
  });

  it("dry run reports the changes without bytes", async () => {
    const r = await editWorkbook(src, { ops: [{ op: "set_cell", sheet: "Data", ref: "B3", value: 125 }], recalc: "never" }, { dryRun: true, tools: null });
    expect(r.ok && r.bytes).toBeUndefined();
    expect(r.ok && r.changes[0]).toContain('"120" -> "125"');
    expect(r.ok && r.parts.changed).toContain("xl/worksheets/sheet1.xml");
  });

  it("outlines sheets, header rows and labels", () => {
    const o = outlineWorkbook(src).join("\n");
    expect(o).toContain('[Sheet "Data"] A1:E8');
    expect(o).toContain("header row 2: Region | Sales | Cost | Margin");
    expect(o).toContain("row labels: North, South, East, West");
  });

  withLibreOffice("recalculates with LibreOffice and refreshes cached values and the chart cache", async () => {
    const r = ok(await editWorkbook(src, { ops: [{ op: "set_cell", sheet: "Data", ref: "B3", value: 220 }] }));
    const s1 = part(r.bytes, "xl/worksheets/sheet1.xml");
    expect(s1).toMatch(/<c r="D3" s="2"><f t="shared" ref="D3:D6" si="0">B3-C3<\/f><v>140<\/v><\/c>/);
    expect(s1).toMatch(/<c r="B7" s="2"><f>SUM\(B3:B6\)<\/f><v>470<\/v><\/c>/);
    expect(part(r.bytes, "xl/worksheets/sheet2.xml")).toMatch(/<f>SUM\(Data!B3:B6\)<\/f><v>470<\/v>/);
    expect(part(r.bytes, "xl/charts/chart1.xml")).toContain('<c:pt idx="0"><c:v>220</c:v></c:pt>');
    expect(r.changes.join("\n")).toContain("recalculated with LibreOffice");
  });
});

describe("editWorkbook on a compiled workbook", () => {
  it("edits the example cash plan: an input by label and a new month row", async () => {
    const built = await buildWorkbook(EXAMPLE_WORKBOOK_SPEC, { recalc: "never", evaluate: "never" });
    if (!built.ok) throw new Error(built.feedback);
    const o = outlineWorkbook(built.bytes).join("\n");
    expect(o).toContain('[Sheet "Assumptions"]');
    const r = ok(
      await editWorkbook(
        built.bytes,
        {
          ops: [
            { op: "set_cell", sheet: "Assumptions", ref: "B3", value: 130 },
            { op: "rename_sheet", sheet: "Plan", to: "Monthly plan" },
          ],
          recalc: "never",
        },
        { tools: null },
      ),
    );
    const cmp = comparePackages(built.bytes, r.bytes);
    expect(cmp.recompressed).toEqual([]);
    expect(cmp.identical.length).toBeGreaterThan(5);
    expect((await validatePackage(r.bytes, "xlsx")).issues).toEqual([]);
    const text = (await readText(r.bytes, { kind: "xlsx" })).text;
    expect(text).toContain("[Sheet: Monthly plan]");
  });
});

describe("update_chart on a workbook chart", () => {
  const spec = {
    locale: "en-GB",
    title: "Website visits and sign-ups",
    sheets: [
      {
        name: "Monthly",
        tables: [
          {
            name: "Monthly",
            at: "A1",
            columns: [{ header: "Month" }, { header: "Visits", numFmt: "#,##0" }, { header: "Sign-ups", numFmt: "#,##0" }],
            rows: [["Jan", 12400, 310], ["Feb", 13100, 342], ["Mar", 15800, 401]],
          },
        ],
        charts: [{ type: "column", title: "Website visits per month", anchor: "E2", categories: "Monthly!A2:A4", series: [{ name: "Visits", values: "Monthly!B2:B4" }] }],
      },
    ],
  };

  it("swaps the series to another column by its header, renames it and sets the title; the rest stays", async () => {
    const built = await buildWorkbook(spec as never);
    if (!built.ok) throw new Error("build");
    const r = ok(
      await editWorkbook(built.bytes, { ops: [{ op: "update_chart", sheet: "Monthly", chart: "Website visits per month", title: "Sign-ups per month", series: [{ values: "Sign-ups" }] }], recalc: "never" }, { tools: null }),
    );
    const chart = part(r.bytes, "xl/charts/chart1.xml");
    expect(chart).toContain("<c:f>Monthly!$C$4:$C$6</c:f>");
    expect(chart).not.toContain("$B$4:$B$6");
    expect(chart).toContain("<a:t>Sign-ups per month</a:t>");
    expect(chart).toContain("<c:v>Sign-ups</c:v>");
    expect(chart).toContain('<c:pt idx="2"><c:v>401</c:v></c:pt>');
    const cmp = comparePackages(built.bytes, r.bytes);
    expect(cmp.identical).toContain("xl/worksheets/sheet1.xml");
    expect(cmp.identical).toContain("xl/drawings/drawing1.xml");
    expect((await validatePackage(r.bytes, "xlsx")).issues).toEqual([]);
  });

  it("names the charts on the sheet when the chart is not found", async () => {
    const built = await buildWorkbook(spec as never);
    if (!built.ok) throw new Error("build");
    const r = await editWorkbook(built.bytes, { ops: [{ op: "update_chart", sheet: "Monthly", chart: "Revenue", series: [{ values: "B2:B4" }] }], recalc: "never" }, { tools: null });
    expect(r.ok).toBe(false);
    if (!r.ok) expect(r.candidates.join(" ")).toContain("Website visits per month");
  });
});

describe("update_chart on side-by-side bars", () => {
  it("changes the series in the order of the spec and keeps their colours", async () => {
    const values = [["Region", "Revenue", "Plan", "Forecast"], ["North", 12, 11, 14], ["South", 18, 19, 21]];
    const cells = values.flatMap((row, r) => row.map((value, c) => ({ ref: `${"ABCD"[c]}${r + 1}`, value })));
    const series = [{ name: "Revenue", values: "B2:B3", color: "112233" }, { name: "Plan", values: "C2:C3", color: "445566" }];
    const built = await buildWorkbook({ sheets: [{ name: "Data", cells, charts: [{ type: "bar", title: "Result", anchor: "F2", categories: "A2:A3", series }] }] });
    if (!built.ok) throw new Error(built.feedback);
    const r = ok(await editWorkbook(built.bytes, { ops: [{ op: "update_chart", sheet: "Data", chart: "Result", series: [{ values: "Revenue" }, { values: "Forecast" }] }], recalc: "never" }, { tools: null }));
    const saved = part(r.bytes, "xl/charts/chart1.xml").split("<c:ser>").slice(1);
    expect(saved.map((s) => [/<c:v>([^<]*)/.exec(s)?.[1], /srgbClr val="(\w+)"/.exec(s)?.[1]])).toEqual([["Revenue", "112233"], ["Forecast", "445566"]]);
  });
});

describe("charts over results that an edit on another sheet changes", () => {
  const X = "xl/charts/chart1.xml";
  const numbers = (bytes: Uint8Array, name: string) => [...part(bytes, name).matchAll(/<c:numCache>.*?<\/c:numCache>/gs)].map((m) => [...m[0].matchAll(/<c:v>([^<]*)/g)].map((v) => v[1]));
  const chart = (title: string, sheet: string) => ({ type: "bar", title, anchor: "E2", categories: `${sheet}!A2:A3`, series: [{ name: "Value", values: `${sheet}!B2:B3` }] });
  const source = async () => {
    const built = await buildWorkbook(
      {
        locale: "en-US",
        sheets: [
          { name: "Input", cells: [{ ref: "A1", value: "Growth" }, { ref: "B1", value: 2 }] },
          { name: "Calc", cells: [{ ref: "A2", value: "North" }, { ref: "A3", value: "South" }, { ref: "B2", formula: "=10*Input!B1" }, { ref: "B3", formula: "=20*Input!B1" }] },
          { name: "Fixed", cells: [{ ref: "A2", value: "East" }, { ref: "A3", value: "West" }, { ref: "B2", value: 7 }, { ref: "B3", value: 8 }] },
          { name: "Board", cells: [{ ref: "A1", value: "Charts" }], charts: [chart("Result", "Calc"), { ...chart("Fixed", "Fixed"), anchor: "E24" }] },
        ],
      },
    );
    if (!built.ok) throw new Error(built.feedback);
    // The first edit saves the results and the chart caches.
    return ok(await editWorkbook(built.bytes, { ops: [{ op: "set_range", sheet: "Calc", ref: "A2", values: [["Northern"]] }] })).bytes;
  };

  withLibreOffice("refreshes the chart and leaves a chart over other cells alone", async () => {
    const src = await source();
    expect(numbers(src, X)).toEqual([["20", "40"]]);
    const r = ok(await editWorkbook(src, { ops: [{ op: "set_cell", sheet: "Input", ref: "B1", value: 5 }] }));
    expect(part(r.bytes, "xl/worksheets/sheet2.xml")).toContain("<v>100</v>");
    expect(numbers(r.bytes, X)).toEqual([["50", "100"]]);
    expect(r.changes).toContain("1 chart cache refreshed");
    expect(comparePackages(src, r.bytes).changed.filter((n) => n.includes("charts/"))).toEqual([X]);
  });

  withLibreOffice("keeps the saved numbers of a chart that reads a name or whole columns", async () => {
    const pkg = new OfficePackage(await source());
    const plain = pkg.need(X);
    for (const range of ["Values", "$B:$B"]) {
      pkg.write(X, plain.replace(/(<c:val>.*?<c:f>)[^<]*/s, (_m, head: string) => `${head}Calc!${range}`));
      const r = ok(await editWorkbook(pkg.save().bytes, { ops: [{ op: "set_cell", sheet: "Calc", ref: "D1", value: 5 }] }));
      expect(part(r.bytes, X)).toContain(`<c:f>Calc!${range}</c:f>`);
      expect(numbers(r.bytes, X)).toEqual([["20", "40"]]);
    }
  });

  describe("through names and lists of ranges", () => {
    // The first chart reads `values`; `names` are the defined names of the workbook.
    const reading = async (values: string, names = "") => {
      const pkg = new OfficePackage(await source());
      pkg.write(X, pkg.need(X).replace(/(<c:val>.*?<c:f>)[^<]*/s, (_m, head: string) => head + values));
      if (names) pkg.write("xl/workbook.xml", pkg.need("xl/workbook.xml").replace("</sheets>", `</sheets><definedNames>${names}</definedNames>`));
      return pkg.save().bytes;
    };
    const grow = async (src: Uint8Array) => ok(await editWorkbook(src, { ops: [{ op: "set_cell", sheet: "Input", ref: "B1", value: 5 }] }));

    withLibreOffice.each([
      ["a name", "[0]!Vals", '<definedName name="Vals">Calc!$B$2:$B$3</definedName>'],
      ["a name that stands for another name", "[0]!Vals", '<definedName name="Base">Calc!$B$2:$B$3</definedName><definedName name="Vals">Base</definedName>'],
      ["a name that a sheet has for itself", "Calc!Vals", '<definedName name="Vals">Fixed!$B$2:$B$3</definedName><definedName name="Vals" localSheetId="1">Calc!$B$2:$B$3</definedName>'],
      ["a list of cells", "(Calc!$B$2,Calc!$B$3)", ""],
      ["a name for a list", "[0]!Vals", '<definedName name="Vals">Calc!$B$2,Calc!$B$3</definedName>'],
    ])("refreshes a chart that reads %s", async (_what, values, names) => {
      const r = await grow(await reading(values, names));
      expect(numbers(r.bytes, X)).toEqual([["50", "100"]]);
      expect(part(r.bytes, X)).toContain(`<c:f>${values}</c:f>`);
      expect(r.warnings).toEqual([]);
    });

    withLibreOffice.each([
      ["a name with a formula", "[0]!Vals", '<definedName name="Vals">OFFSET(Calc!$B$2,0,0,2,1)</definedName>'],
      ["whole columns", "Calc!$B:$B", ""],
    ])("says that a chart over %s can be old", async (_what, values, names) => {
      const src = await reading(values, names);
      const r = await grow(src);
      expect(numbers(r.bytes, X)).toEqual([["20", "40"]]);
      expect(r.warnings).toHaveLength(1);
      expect(r.warnings[0]).toContain(`'Board' chart 1 "Result" (${values})`);
      // An edit of a sheet that the chart does not read has nothing to warn about.
      expect(ok(await editWorkbook(src, { ops: [{ op: "set_cell", sheet: "Fixed", ref: "B2", value: 9 }] })).warnings).toEqual([]);
    });

    withLibreOffice("leaves a chart alone when its name is missing, broken, constant or in another workbook", async () => {
      for (const [values, names] of [["[0]!Gone", ""], ["[0]!Vals", '<definedName name="Vals">Calc!#REF!</definedName>'], ["[0]!Vals", '<definedName name="Vals">{20,40}</definedName>'], ["[1]Calc!$B$2:$B$3", ""], ["[0]!Vals", '<definedName name="Vals">Vals</definedName>']] as const) {
        const r = await grow(await reading(values, names));
        expect(numbers(r.bytes, X)).toEqual([["20", "40"]]);
        expect(r.warnings.filter((w) => w.includes("chart"))).toEqual([]);
      }
    });
  });

  withLibreOffice("leaves every chart alone when no result changes", async () => {
    const src = await source();
    const r = ok(await editWorkbook(src, { ops: [{ op: "set_cell", sheet: "Input", ref: "C1", value: 5 }] }));
    expect(comparePackages(src, r.bytes).changed.filter((n) => n.includes("charts/"))).toEqual([]);
  });
});

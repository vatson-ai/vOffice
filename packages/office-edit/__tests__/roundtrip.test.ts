import { readdirSync, readFileSync } from "node:fs";
import { basename, dirname, join } from "node:path";
import { fileURLToPath } from "node:url";
import { buildDeck } from "@vatsonai/office-compile";
import { validatePackage } from "@vatsonai/office-render";
import { EXAMPLE_DECK_SPEC } from "@vatsonai/office-spec";
import { comparePackages, editDeck, editDocument, editWorkbook, type EditResult, type EditSuccess, type WorkbookEditPlanInput } from "../src/index";
import { OfficePackage } from "../src/package";
import { Book } from "../src/xlsx/book";
import { restsOnUncomputed } from "../src/xlsx/uncomputed";
import { fieldDocument, handDeck, handDocument, handWorkbook, reviewedDocument, tools, zipOf } from "./fixtures";

// Issue 33: an edit never changes what it does not target. Runs on the example
// files of this repository and on the hand-written files.

const withLibreOffice = it.skipIf(!tools);

function ok(r: EditResult): EditSuccess & { bytes: Uint8Array } {
  if (!r.ok) throw new Error(`${r.error} | candidates: ${r.candidates.join("; ")}`);
  return r as EditSuccess & { bytes: Uint8Array };
}

const part = (bytes: Uint8Array, name: string) => new OfficePackage(bytes).need(name);
const same = (a: Uint8Array, b: Uint8Array) => Buffer.compare(a, b) === 0;

const dir = join(dirname(fileURLToPath(import.meta.url)), "../../../examples/files");
const examples = readdirSync(dir, { recursive: true, encoding: "utf8" })
  .filter((f) => /\.(docx|xlsx|pptx)$/.test(f))
  .sort()
  .map((f): [string, Uint8Array] => [basename(f), new Uint8Array(readFileSync(join(dir, f)))]);
const built = await buildDeck(EXAMPLE_DECK_SPEC, { render: "never" });
if (!built.ok) throw new Error(built.feedback);
const files: [string, Uint8Array][] = [...examples, ["hand.docx", handDocument()], ["reviewed.docx", reviewedDocument()], ["fields.docx", fieldDocument()], ["short-fields.docx", fieldDocument(true)], ["hand.xlsx", handWorkbook()], ["hand.pptx", handDeck(built.bytes)]];
const ofKind = (kind: string) => files.filter(([name]) => name.endsWith(kind));

/** Texts of a part that sit whole in one run and occur in it once. */
function uniqueTexts(xml: string, tag: string): string[] {
  const all = [...xml.matchAll(new RegExp(`<${tag}(?: [^>]*)?>([^<&]+)</${tag}>`, "g"))].map((m) => m[1]!.trim());
  return all.filter((t) => t.length > 8 && !/[[\]{}]/.test(t) && xml.split(t).length === 2);
}

describe("an edit changes only its target", () => {
  it("has files of every kind", () => {
    for (const kind of ["docx", "xlsx", "pptx"]) expect(ofKind(kind).length).toBeGreaterThan(1);
  });

  it.each(files)("%s: saving without an edit gives the same bytes", (_name, src) => {
    expect(same(new OfficePackage(src).save().bytes, src)).toBe(true);
  });

  it.each(ofKind("docx"))("%s: a replaced text changes that text and nothing else", async (_name, src) => {
    const xml = part(src, "word/document.xml");
    const find = uniqueTexts(xml, "w:t").at(-1)!;
    expect(same(ok(await editDocument(src, { ops: [{ op: "replace_text", find, replace: find }] })).bytes, src)).toBe(true);
    const r = ok(await editDocument(src, { ops: [{ op: "replace_text", find, replace: "Zebra" }] }));
    expect(comparePackages(src, r.bytes)).toMatchObject({ changed: ["word/document.xml"], added: [], removed: [], recompressed: [] });
    const plain = (s: string) => s.replace(/<w:t xml:space="preserve">/g, "<w:t>");
    expect(plain(part(r.bytes, "word/document.xml"))).toBe(plain(xml.replace(find, "Zebra")));
  });

  it.each(ofKind("pptx"))("%s: a replaced text changes that text and nothing else", async (_name, src) => {
    const name = "ppt/slides/slide2.xml";
    const xml = part(src, name);
    const find = uniqueTexts(xml, "a:t")[0]!;
    expect(same(ok(await editDeck(src, { ops: [{ op: "replace_text", slide: 2, find, replace: find }] })).bytes, src)).toBe(true);
    const r = ok(await editDeck(src, { ops: [{ op: "replace_text", slide: 2, find, replace: "Zebra" }] }));
    expect(comparePackages(src, r.bytes)).toMatchObject({ changed: [name], added: [], removed: [], recompressed: [] });
    expect(part(r.bytes, name)).toBe(xml.replace(find, "Zebra"));
  });

  withLibreOffice.each(ofKind("xlsx"))("%s: a number in a free cell leaves every other cell alone", async (_name, src) => {
    const r = ok(await editWorkbook(src, { ops: [{ op: "set_cell", sheet: new OfficePackage(src).need("xl/workbook.xml").match(/<sheet [^>]*?name="([^"]*)"/)![1]!, ref: "AZ1", value: 7 }] }));
    const name = "xl/worksheets/sheet1.xml";
    const cells = (xml: string) => (xml.match(/<c r="[^>]*?(?:\/>|>.*?<\/c>)/gs) ?? []).filter((c) => !c.startsWith('<c r="AZ1"'));
    expect(cells(part(r.bytes, name))).toEqual(cells(part(src, name)));
    expect(comparePackages(src, r.bytes).changed.filter((n) => /worksheets|charts|drawings|tables|styles/.test(n))).toEqual([name]);
  });
});

// A workbook saved by Excel with results that LibreOffice cannot work out.
const FOREIGN: [string, string, string][] = [
  ["A2", "MYADDIN(Input!B1)", "42"],
  ["A3", "_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1)(Input!B1)", "3"],
  ["A4", 'CUBEVALUE("ThisWorkbookDataModel","[Measures].[Sales]")', "1234"],
  ["A5", 'GETPIVOTDATA("Sales",$H$1)', "99"],
  ["A6", "A2+1", "43"],
];

function foreignWorkbook(extra = "", calcPr = '<calcPr calcId="191029"/>'): Uint8Array {
  const X = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
  const S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const P = "http://schemas.openxmlformats.org/package/2006";
  const T = "application/vnd.openxmlformats-officedocument.spreadsheetml";
  const rows = FOREIGN.map(([ref, f, v]) => `<row r="${ref.slice(1)}"><c r="${ref}"><f>${f}</f><v>${v}</v></c></row>`).join("");
  return zipOf({
    "[Content_Types].xml": `${X}<Types xmlns="${P}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${T}.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="${T}.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="${T}.worksheet+xml"/></Types>`,
    "_rels/.rels": `${X}<Relationships xmlns="${P}/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    "xl/workbook.xml": `${X}<workbook xmlns="${S}" xmlns:r="${R}"><sheets><sheet name="Input" sheetId="1" r:id="rId1"/><sheet name="Calc" sheetId="2" r:id="rId2"/></sheets>${calcPr}</workbook>`,
    "xl/_rels/workbook.xml.rels": `${X}<Relationships xmlns="${P}/relationships"><Relationship Id="rId1" Type="${R}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${R}/worksheet" Target="worksheets/sheet2.xml"/></Relationships>`,
    "xl/worksheets/sheet1.xml": `${X}<worksheet xmlns="${S}"><sheetData><row r="1"><c r="B1"><v>2</v></c><c r="C1"><v>5</v></c></row></sheetData></worksheet>`,
    "xl/worksheets/sheet2.xml": `${X}<worksheet xmlns="${S}"><sheetData>${rows}${extra}</sheetData></worksheet>`,
  });
}

describe("recalculation keeps results that LibreOffice cannot compute", () => {
  const edit = async (src: Uint8Array, ops: WorkbookEditPlanInput["ops"]) => ok(await editWorkbook(src, { ops }));
  const calc = (bytes: Uint8Array) => part(bytes, "xl/worksheets/sheet2.xml");
  const free = { op: "set_cell", sheet: "Input", ref: "D1", value: 1 } as const;

  withLibreOffice("keeps them, says so and asks Excel to recalculate", async () => {
    const src = foreignWorkbook();
    const r = await edit(src, [free]);
    expect(calc(r.bytes)).toBe(calc(src));
    expect(part(r.bytes, "xl/workbook.xml")).toContain('fullCalcOnLoad="1"');
    expect(r.warnings).toHaveLength(1);
    expect(r.warnings[0]).toMatch(/LibreOffice cannot compute 4 formulas .*'Calc'!A2.*saved results were kept/);
    // The flag this edit leaves behind does not cost the next edit those results.
    expect(calc((await edit(r.bytes, [{ ...free, value: 2 }])).bytes)).toBe(calc(src));
  });

  withLibreOffice("follows them through inserted and deleted rows and a renamed sheet", async () => {
    const r = await edit(foreignWorkbook(), [
      { op: "insert_rows", sheet: "Calc", before: 2, count: 3, copyStyle: false },
      { op: "delete_rows", sheet: "Calc", row: 3 },
      { op: "rename_sheet", sheet: "Calc", to: "Model" },
    ]);
    const xml = calc(r.bytes);
    for (const [ref, , v] of FOREIGN) expect(xml).toMatch(new RegExp(`<c r="A${Number(ref.slice(1)) + 2}"><f>[^<]*</f><v>${v}</v></c>`));
  });

  withLibreOffice("still shows an error that the edit causes", async () => {
    const r = await edit(foreignWorkbook('<row r="9"><c r="A9"><f>10/Input!C1</f><v>2</v></c></row>'), [{ op: "set_cell", sheet: "Input", ref: "C1", value: 0 }]);
    expect(calc(r.bytes)).toContain('<c r="A9" t="e"><f>10/Input!C1</f><v>#DIV/0!</v></c>');
    expect(calc(r.bytes)).toContain("<v>1234</v>");
    expect(r.warnings.join("\n")).toContain("'Calc'!A9 =10/Input!C1 evaluates to #DIV/0!");
  });

  withLibreOffice("does not keep the result of a formula that lost a cell it reads", async () => {
    const r = await edit(foreignWorkbook(), [{ op: "delete_rows", sheet: "Calc", row: 1 }]);
    expect(calc(r.bytes)).toContain('<c r="A4" t="e"><f>GETPIVOTDATA("Sales",#REF!)</f>');
    expect(calc(r.bytes)).toContain('<c r="A1"><f>MYADDIN(Input!B1)</f><v>42</v></c>');
  });

  describe("when the formula hides the error", () => {
    const cell = (ref: string, f: string, v: string | number) => `<c r="${ref}"><f>${f}</f><v>${v}</v></c>`;
    const row = (n: number, ...cells: string[]) => `<row r="${n}">${cells.join("")}</row>`;
    const free2 = { ...free, value: 3 };
    const masked = [
      row(9, cell("A9", "IFERROR(MYADDIN(Input!B1),0)", 42), cell("B9", "IF(ISERROR(_xll.BDP(1)),0,1)", 1), cell("C9", 'IFERROR(GETPIVOTDATA("Sales",$H$1),0)', 99)),
      row(10, cell("A10", "SUM(A9:C9)", 142), cell("B10", "IFERROR(A2,0)", 42), cell("C10", "COUNT(A2:A3)", 2)),
    ].join("");

    withLibreOffice("keeps the result, and the results that read it", async () => {
      const src = foreignWorkbook(masked);
      const r = await edit(src, [free]);
      expect(calc(r.bytes)).toBe(calc(src));
      expect(r.warnings).toHaveLength(1);
      expect(r.warnings[0]).toMatch(/LibreOffice cannot compute 7 formulas/);
      expect(part(r.bytes, "xl/workbook.xml")).toContain('fullCalcOnLoad="1"');
      expect(calc((await edit(r.bytes, [free2])).bytes)).toBe(calc(src));
    });

    withLibreOffice("computes the formulas that read a kept result from that result", async () => {
      const extra =
        row(9, cell("A9", "IFERROR(MYADDIN(1),0)", 4200), cell("B9", "A9+Input!C1", 4205), cell("C9", "IF(ISERROR(A2),0,A2*Input!C1)", 210), cell("D9", "A2/Input!C1", 8.4)) +
        row(10, '<c r="A10" t="str"><f>IFERROR(MYADDIN(2),"none")</f><v>Gold</v></c>', '<c r="B10" t="str"><f>A10&amp;Input!C1</f><v>Gold5</v></c>');
      const r = await edit(foreignWorkbook(extra), [
        { op: "set_cell", sheet: "Input", ref: "C1", value: 0 },
        { op: "set_cell", sheet: "Calc", ref: "C20", formula: "=A9+1" },
        { op: "set_cell", sheet: "Calc", ref: "D20", formula: "=IFERROR(A2,0)*2" },
      ]);
      const xml = calc(r.bytes);
      for (const want of [cell("A9", "IFERROR(MYADDIN(1),0)", 4200), cell("B9", "A9+Input!C1", 4200), cell("C9", "IF(ISERROR(A2),0,A2*Input!C1)", 0), cell("C20", "A9+1", 4201), cell("D20", "IFERROR(A2,0)*2", 84), "<v>Gold</v>", "<v>Gold0</v>"]) expect(xml).toContain(want);
      // An error that the edit causes in such a reader is real.
      expect(xml).toContain('<c r="D9" t="e"><f>A2/Input!C1</f><v>#DIV/0!</v></c>');
      expect(r.warnings.join("\n")).toContain("'Calc'!D9 =A2/Input!C1 evaluates to #DIV/0!");
      expect(r.warnings[0]).toMatch(/cannot compute 6 formulas .*results that read them/);
    });

    withLibreOffice("computes the readers after rows moved and when a kept cell leads a shared formula", async () => {
      const extra =
        row(9, '<c r="A9"><f t="shared" ref="A9:A10" si="0">IFERROR(MYADDIN(B9),Input!$C$1)</f><v>70</v></c>') +
        row(10, '<c r="A10"><f t="shared" si="0"/><v>5</v></c>') +
        row(11, cell("A11", "SUM(A9:A10)", 75));
      const r = await edit(foreignWorkbook(extra), [
        { op: "insert_rows", sheet: "Calc", before: 2, count: 1, copyStyle: false },
        { op: "set_cell", sheet: "Input", ref: "C1", value: 8 },
      ]);
      const xml = calc(r.bytes);
      for (const [ref, v] of [["A10", 70], ["A11", 8], ["A12", 78]]) expect(xml).toMatch(new RegExp(`<c r="${ref}"><f[^>]*?(?:/>|>[^<]*</f>)<v>${v}</v></c>`));
    });

    withLibreOffice("keeps the reader of a kept result when LibreOffice fails on the reader too", async () => {
      const src = foreignWorkbook(row(9, cell("A9", "IFERROR(A2+CELL(\"nosuch\"),0)", 50)));
      const r = await edit(src, [free]);
      expect(calc(r.bytes)).toBe(calc(src));
      expect(r.warnings[0]).toContain("'Calc'!A9");
    });

    withLibreOffice("finds the readers through shared formulas, whole columns, names and other sheets", async () => {
      const extra =
        row(9, cell("A9", "IFERROR(MYADDIN(Input!B1),0)", 42), cell("D9", "IFERROR(MYADDIN(1),0)", 7)) +
        row(10, '<c r="A10"><f t="shared" ref="A10:A11" si="0">A9+1</f><v>43</v></c>', cell("B10", "SUM(D:D)", 7), cell("C10", "Margin*2", 84)) +
        row(11, '<c r="A11"><f t="shared" si="0"/><v>44</v></c>', cell("B11", "SUM($9:$9)", 49));
      const src = foreignWorkbook(extra, '<definedNames><definedName name="Margin">Calc!$A$9</definedName></definedNames><calcPr calcId="191029"/>');
      expect(calc((await edit(src, [free])).bytes)).toBe(calc(src));
    });

    it("finds the readers of a table and tells unknown functions from known ones", () => {
      const book = new Book(new OfficePackage(handWorkbook()));
      const formulas = [
        ["Data", "C4", "IFERROR(_xlfn.lambda(_xlpm.x,_xlpm.x)(1),0)"],
        ["Summary", "F1", "SUM(Regions[Cost])"],
        ["Summary", "F2", "Summary!F1&\"b\""],
        ["Summary", "F3", "_xlfn.XLOOKUP(1,Other[Net (eur)],'sheet (x)'!A1:A2)&\"foo(\""],
        ["Summary", "F4", "SUM(Data!A1:B9)"],
      ].map(([sheet, ref, formula]) => ({ sheet: sheet!, ref: ref!, formula: formula! }));
      expect([...restsOnUncomputed(book, formulas, new Set())].sort()).toEqual(["data!C4", "summary!F1", "summary!F2"]);
    });

    withLibreOffice("still updates every other formula", async () => {
      const own = row(11, cell("A11", "IFERROR(Input!C1*2,0)", 10), cell("B11", "IFERROR(10/Input!C1,-1)", 2), cell("C11", '"myaddin("&amp;Input!C1', 1).replace("<c ", '<c t="str" '), cell("D11", "Input!C1+1", 500));
      const r = await edit(foreignWorkbook(masked + own), [{ op: "set_cell", sheet: "Input", ref: "C1", value: 0 }]);
      const xml = calc(r.bytes);
      expect(xml).toContain(masked);
      for (const v of [0, -1, "myaddin(0", 1]) expect(xml.slice(xml.indexOf('<row r="11">'))).toContain(`<v>${v}</v>`);
      expect(xml).not.toContain("<v>500</v>");
    });

    withLibreOffice("does not hold on to a fallback that Excel saved too", async () => {
      const r = await edit(foreignWorkbook(row(9, cell("A9", "IFERROR(MYADDIN(1),Input!C1)", 5))), [{ op: "set_cell", sheet: "Input", ref: "C1", value: 8 }]);
      expect(calc(r.bytes)).toContain(cell("A9", "IFERROR(MYADDIN(1),Input!C1)", 8));
    });

    withLibreOffice("does not take a placeholder 0 for a result", async () => {
      const r = await edit(foreignWorkbook(row(9, cell("A9", "IFERROR(MYADDIN(1),5)", 0)), '<calcPr fullCalcOnLoad="1"/>'), [free]);
      expect(calc(r.bytes)).toContain(cell("A9", "IFERROR(MYADDIN(1),5)", 5));
    });
  });

  withLibreOffice("does not take a placeholder 0 for a result", async () => {
    const r = await edit(foreignWorkbook('<row r="9"><c r="A9"><f>NOSUCH(1)</f><v>0</v></c></row>', '<calcPr fullCalcOnLoad="1"/>'), [free]);
    expect(calc(r.bytes)).toContain('<c r="A9" t="e"><f>NOSUCH(1)</f><v>#NAME?</v></c>');
  });

  withLibreOffice("keeps the digits Excel saved when the result is the same", async () => {
    const src = foreignWorkbook('<row r="9"><c r="A9"><f>1/3</f><v>0.33333333333333331</v></c><c r="B9"><f>0.1+0.2</f><v>0.30000000000000004</v></c></row>');
    expect(calc((await edit(src, [free])).bytes)).toBe(calc(src));
  });
});

describe("an edit that changes no value leaves the formula results alone", () => {
  const edit = async (src: Uint8Array, ops: WorkbookEditPlanInput["ops"]) => ok(await editWorkbook(src, { ops }));
  const width = { op: "set_column_width", sheet: "Input", columns: "B", width: 20 } as const;
  const bold = { op: "set_cell", sheet: "Data", style: { bold: true } } as const;
  // A result from another day: any recalculation replaces it.
  const today = '<row r="9"><c r="A9"><f>TODAY()</f><v>40000</v></c></row>';
  const hand = handWorkbook();

  withLibreOffice("a column width changes one sheet and nothing else", async () => {
    const src = foreignWorkbook(today);
    const r = await edit(src, [width]);
    expect(comparePackages(src, r.bytes)).toMatchObject({ changed: ["xl/worksheets/sheet1.xml"], added: [], removed: [] });
    expect(r.warnings).toEqual([]);
    expect(r.changes).toHaveLength(1);
  });

  it.each(["auto", "never"] as const)("a style keeps the results, the calculation chain and the charts (recalc: %s)", async (recalc) => {
    const r = ok(await editWorkbook(hand, { ops: [{ ...bold, ref: "B5" }, { ...bold, ref: "D3" }, { ...width, sheet: "Data" }], recalc }));
    const cmp = comparePackages(hand, r.bytes);
    expect(cmp).toMatchObject({ added: [], removed: [] });
    expect(cmp.changed.sort()).toEqual(["xl/styles.xml", "xl/worksheets/sheet1.xml"]);
    expect(r.warnings).toEqual([]);
    const s1 = part(r.bytes, "xl/worksheets/sheet1.xml");
    for (const v of ["<v>370</v>", "<v>110</v>", "<v>37</v>"]) expect(s1).toContain(v);
    expect((await validatePackage(r.bytes, "xlsx")).issues).toEqual([]);
  });

  withLibreOffice("a value next to a style still recalculates", async () => {
    const r = await edit(foreignWorkbook(today), [width, { op: "set_cell", sheet: "Input", ref: "D1", value: 1 }]);
    expect(part(r.bytes, "xl/worksheets/sheet2.xml")).not.toContain("<v>40000</v>");
  });

  withLibreOffice("a formula without a saved result is still computed", async () => {
    const r = await edit(foreignWorkbook('<row r="9"><c r="A9"><f>Input!B1*4</f></c></row>'), [width]);
    expect(part(r.bytes, "xl/worksheets/sheet2.xml")).toContain("<f>Input!B1*4</f><v>8</v>");
  });

  withLibreOffice("a number format recalculates when the workbook computes with the numbers as shown", async () => {
    const pkg = new OfficePackage(hand);
    pkg.write("xl/workbook.xml", pkg.need("xl/workbook.xml").replace("<calcPr ", '<calcPr fullPrecision="0" '));
    const r = await edit(pkg.save().bytes, [{ op: "set_cell", sheet: "Data", ref: "E1", style: { numberFormat: "0" } }]);
    // The rate 0.1 shows as 0, and B8 is the total times the rate.
    expect(part(r.bytes, "xl/worksheets/sheet1.xml")).toContain("<f>B7*Rate</f><v>0</v>");
  });
});

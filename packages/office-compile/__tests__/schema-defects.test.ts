import { tmpdir } from "node:os";
import { type DeckSpecInput, parseDeckSpec } from "@vatsonai/office-spec";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { parseWorkbookSpec } from "@vatsonai/office-spec";
import { findOfficeTools, validatePackage } from "@vatsonai/office-render";
import { evaluateWorkbookSpec } from "../src/xlsx/evaluate";
import { buildDeck, buildDocument, buildWorkbook, compileDeck } from "../src";

// Defects the ECMA-376 schema check (tooling/ooxml-check) and the property
// tests (fuzz.test.ts) found in compiled files.

async function deckParts(input: DeckSpecInput) {
  const parsed = parseDeckSpec(input);
  if (!parsed.ok) throw new Error(JSON.stringify(parsed.issues));
  const zip = await JSZip.loadAsync((await compileDeck(parsed.spec)).bytes);
  const read = async (p: string) => (await zip.file(p)?.async("string")) ?? "";
  return { names: Object.keys(zip.files), read };
}

type ChartType = "column" | "bar" | "line" | "area" | "pie" | "doughnut";

function chartDeck(chart: ChartType): DeckSpecInput {
  return {
    lang: "en-US",
    title: "Chart axes",
    slides: [
      {
        kind: "chart",
        title: "Revenue by quarter",
        chart: { type: chart, categories: ["Q1", "Q2", "Q3"], series: [{ name: "Revenue", values: [10, 12, 15] }] },
      },
    ],
  };
}

describe("deck charts follow the chart schema", () => {
  for (const type of ["column", "bar", "line", "area", "pie", "doughnut"] as const) {
    it(`a 2D ${type} chart names exactly the axes it defines`, async () => {
      const { names, read } = await deckParts(chartDeck(type));
      const chart = await read(names.find((n) => /^ppt\/charts\/chart\d+\.xml$/.test(n))!);
      const group = /<c:(\w+Chart)>([\s\S]*?)<\/c:\1>/.exec(chart)!;
      const named = [...group[2]!.matchAll(/<c:axId val="(\d+)"\/>/g)].map((m) => m[1]);
      const defined = [...chart.matchAll(/<c:(?:catAx|valAx)>\s*<c:axId val="(\d+)"/g)].map((m) => m[1]);
      expect(named).toHaveLength(type === "pie" || type === "doughnut" ? 0 : 2);
      expect(new Set(named)).toEqual(new Set(defined));
      // Only a bar series may say whether negative bars invert their fill.
      if (type !== "column" && type !== "bar") expect(chart).not.toContain("invertIfNegative");
    });
  }

  it("a line chart starts with its grouping and lists each marker before the labels, as the schema requires", async () => {
    const { names, read } = await deckParts(chartDeck("line"));
    const chart = await read(names.find((n) => /^ppt\/charts\/chart\d+\.xml$/.test(n))!);
    expect(chart).toMatch(/<c:lineChart>\s*<c:grouping val="standard"\/>\s*<c:varyColors\b/);
    // Series order: idx, order, tx, spPr, marker, dPt, dLbls, ..., cat, val.
    const ser = /<c:ser>([\s\S]*?)<\/c:ser>/.exec(chart)![1]!;
    expect(ser.indexOf("<c:marker>")).toBeGreaterThan(ser.indexOf("</c:spPr>"));
    expect(ser.indexOf("<c:marker>")).toBeLessThan(ser.indexOf("<c:dLbls>"));
  });
});

describe("the presentation part follows the presentation schema", () => {
  it("lists the notes master before the slides", async () => {
    const { read } = await deckParts(chartDeck("column"));
    const pres = await read("ppt/presentation.xml");
    const order = [...pres.matchAll(/<p:(sldMasterIdLst|notesMasterIdLst|handoutMasterIdLst|sldIdLst|sldSz|notesSz)\b/g)].map((m) => m[1]);
    expect(order).toEqual(["sldMasterIdLst", "notesMasterIdLst", "sldIdLst", "sldSz", "notesSz"]);
  });
});

describe("workbook merges the writer cannot hold", () => {
  it("a merge over millions of cells is a spec error, not a crash in the writer", async () => {
    // Found by fuzz.test.ts: the writer fills every merged cell, so B58:Y1048575 (25 million cells) ran out of memory.
    const r = await buildWorkbook({ sheets: [{ name: "Plan", cells: [{ ref: "A1", value: "x" }], merges: ["B58:Y1048575"] }] }, { recalc: "never", evaluate: "never" });
    expect(r.ok).toBe(false);
    if (!r.ok) expect(r.feedback).toMatch(/merges\[0\]: A merge covers 25164432 cells/);
  });
});

describe("defined names Excel refuses", () => {
  it("R, C and R1C1-style names are spec errors", async () => {
    // Found by fuzz.test.ts: "R" passed the spec check and validatePackage flagged the file; Excel reads R and C as row and column references.
    for (const name of ["R", "c", "R5", "C12", "RC", "R1C1"]) {
      const r = await buildWorkbook({ names: [{ name, ref: "Plan!$A$1" }], sheets: [{ name: "Plan", cells: [{ ref: "A1", value: 1 }] }] }, { recalc: "never", evaluate: "never" });
      expect(r.ok, name).toBe(false);
      if (!r.ok) expect(r.feedback).toContain("looks like a cell reference");
    }
    const ok = await buildWorkbook({ names: [{ name: "Rate", ref: "Plan!$A$1" }], sheets: [{ name: "Plan", cells: [{ ref: "A1", value: 1 }] }] }, { recalc: "never", evaluate: "never" });
    expect(ok.ok).toBe(true);
  });
});

describe("charts the writer refuses", () => {
  it("a scatter chart without categories is a spec error, not a throw", async () => {
    // Found by the fuzzed specs of tooling/office-open-check.mjs: the xlsx writer throws "Scatter style charts must contain a 'categories' range".
    const spec = { sheets: [{ name: "Data", cells: [{ ref: "A1", value: 1 }, { ref: "A2", value: 2 }, { ref: "B1", value: 3 }, { ref: "B2", value: 4 }], charts: [{ type: "scatter" as const, anchor: "D2", series: [{ values: "B1:B2" }] }] }] };
    const r = await buildWorkbook(spec, { recalc: "never", evaluate: "never" });
    expect(r.ok).toBe(false);
    if (!r.ok) expect(r.feedback).toContain("A scatter chart needs categories");
  });
});

describe("layout moves that would leave the grid", () => {
  it("a sheet using the last row keeps its cells where they are when the title row cannot fit", async () => {
    // Found by the fuzzed specs of tooling/office-open-check.mjs: the title row moved A1048576 to row 1048577 and the compiler threw.
    const spec = { title: "Edge", sheets: [{ name: "Data", cells: [{ ref: "B2", value: 1 }, { ref: "A1048576", value: "last row" }, { ref: "C3", formula: "=B2+1" }] }] };
    const r = await buildWorkbook(spec, { recalc: "never", evaluate: "never" });
    expect(r.ok).toBe(true);
    if (r.ok) expect(r.spec.sheets[0]!.cells.map((c) => c.ref)).toContain("A1048576");
  });
});

describe("numbers Excel can read", () => {
  it("very small and very large numbers are written in exponent form", async () => {
    // Found by tooling/office-open-check.mjs: the xlsx writer prints 1e-300 as "0.000...0001" (300 digits)
    // and Excel refuses to open the file; LibreOffice and the schema accept it.
    const values = [1e-300, -4.6e-234, 2.5e-30, 1.7976931348623157e308, 6.02e23, 0.1 + 0.2, 9007199254740992, 1e-7];
    const r = await buildWorkbook({ sheets: [{ name: "Data", title: false, cells: values.map((value, i) => ({ ref: `A${i + 1}`, value })) }] }, { recalc: "never", evaluate: "never" });
    expect(r.ok).toBe(true);
    if (!r.ok) return;
    const sheet = await (await JSZip.loadAsync(r.bytes)).file("xl/worksheets/sheet1.xml")!.async("string");
    const written = [...sheet.matchAll(/<c r="A\d+"[^>]*><v>([^<]*)<\/v>/g)].map((m) => m[1]!);
    expect(written).toHaveLength(values.length);
    for (const [i, v] of written.entries()) {
      expect(v.length, v).toBeLessThanOrEqual(24);
      expect(Number(v)).toBe(values[i]);
    }
  });
});

describe("characters an Office file cannot hold", () => {
  const nasty = "Total\u0000 due\u0007 now\u000b\ufffe\uffff";
  it("control characters and U+FFFE/U+FFFF are dropped from every format, with a warning", async () => {
    // Found by fuzz.test.ts once validatePackage checked characters: decks and documents wrote them raw (Word and PowerPoint refuse such a part).
    const deck = await buildDeck({ title: nasty, slides: [{ kind: "bullets", title: nasty, bullets: [nasty] }] }, { render: "never" });
    const doc = await buildDocument({ title: nasty, blocks: [{ kind: "paragraph", text: nasty }, { kind: "table", columns: [nasty], rows: [[nasty]] }] });
    const book = await buildWorkbook({ title: nasty, sheets: [{ name: "Data", cells: [{ ref: "A2", value: nasty }], tables: [{ at: "C2", columns: [{ header: nasty }], rows: [[nasty]] }] }] }, { recalc: "never", evaluate: "never" });
    for (const [kind, r] of [["pptx", deck], ["docx", doc], ["xlsx", book]] as const) {
      expect(r.ok, kind).toBe(true);
      if (!r.ok) continue;
      expect((await validatePackage(r.bytes, kind)).issues.filter((i) => i.severity === "error"), kind).toEqual([]);
      expect(r.warnings.some((w) => /cannot hold/.test(w.message)), kind).toBe(true);
    }
  });
});

describe("chart text with an exclamation mark", () => {
  it("series names and titles that look like a range stay literal text", async () => {
    // Found by fuzz.test.ts: the xlsx writer reads any name with "!" as a range, so "a!B1" threw
    // (unknown sheet) and "Plan!A1" silently linked the title to a cell.
    const names = ["a!B1", "Plan!A1", "Sales!2027 & <more>", "tab\there k76#!O$s ["];
    const r = await buildWorkbook({ sheets: [{ name: "Plan", cells: [{ ref: "B2", value: 1 }, { ref: "B3", value: 2 }], charts: names.map((name, i) => ({ type: "column" as const, title: name, anchor: `D${2 + i * 16}`, series: [{ name, values: "B2:B3" }] })) }] }, { recalc: "never", evaluate: "never" });
    expect(r.ok).toBe(true);
    if (!r.ok) return;
    const zip = await JSZip.loadAsync(r.bytes);
    for (const [i, name] of names.entries()) {
      const xml = await zip.file(`xl/charts/chart${i + 1}.xml`)!.async("string");
      expect(xml, name).not.toContain("<c:strRef>");
      const esc = name.replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;");
      expect(xml.split(`<c:v>${esc}</c:v>`).length - 1 + xml.split(`<a:t>${esc}</a:t>`).length - 1, name).toBeGreaterThanOrEqual(2);
    }
    expect((await validatePackage(r.bytes, "xlsx")).issues.filter((i) => i.severity === "error")).toEqual([]);
  });
});

describe("table headers with a tab or line break", () => {
  it("the column name keeps the character, so it matches the header cell", async () => {
    // Found by tooling/office-open-check.mjs: the writer put a raw tab in the tableColumn name attribute,
    // XML reads it as a space, the name no longer matched the header cell and Excel refused the file.
    const r = await buildWorkbook({ sheets: [{ name: "Data", title: false, cells: [], tables: [{ at: "A1", columns: [{ header: "tab\there" }, { header: "two\nlines" }], rows: [[1, 2]] }] }] }, { recalc: "never", evaluate: "never" });
    expect(r.ok).toBe(true);
    if (!r.ok) return;
    const table = await (await JSZip.loadAsync(r.bytes)).file("xl/tables/table1.xml")!.async("string");
    expect(table).toMatch(/name="tab&#(?:9|x9);here"/);
    expect(table).toMatch(/name="two&#(?:10|xA);lines"/);
  });
});

describe("a LibreOffice recalc that fails", () => {
  it("in auto mode falls back to the built-in evaluator with a warning instead of throwing", async () => {
    // Found by tooling/office-open-check.mjs: LibreOffice failed on one fuzzed ar-SA workbook and buildWorkbook threw.
    const spec = { sheets: [{ name: "Data", cells: [{ ref: "A2", value: 2 }, { ref: "B2", formula: "A2*3" }] }] };
    const tools = { soffice: "/usr/bin/false", pdftoppm: "/usr/bin/false" };
    const r = await buildWorkbook(spec, { tools });
    expect(r.ok).toBe(true);
    if (!r.ok) return;
    expect(r.recalculated).toBe(false);
    expect(r.warnings.some((w) => /LibreOffice recalculation failed/.test(w.message))).toBe(true);
    await expect(buildWorkbook(spec, { tools, recalc: "always" })).rejects.toThrow();
  });
});

describe("deck chart with an empty category", () => {
  it("the embedded workbook's shared strings cover every cell", async () => {
    // Found by validate:ooxml over the property-test outputs: the chart writer leaves an empty label out of
    // the embedded workbook's shared strings but still points the cell at it, so later indexes run past the table.
    const r = await buildDeck({ title: "T", slides: [{ kind: "chart", title: "Sales", chart: { type: "column", categories: ["Q1", "", "Q3"], series: [{ name: "Sales", values: [3, 4, 5] }] } }] }, { render: "never" });
    expect(r.ok).toBe(true);
    if (!r.ok) return;
    const zip = await JSZip.loadAsync(r.bytes);
    const embedded = Object.keys(zip.files).filter((n) => n.endsWith(".xlsx"));
    expect(embedded.length).toBeGreaterThan(0);
    for (const n of embedded) {
      const report = await validatePackage(await zip.file(n)!.async("uint8array"), "xlsx");
      expect(report.issues.filter((i) => i.code === "bad_shared_string_ref"), n).toEqual([]);
    }
  });
});

describe("a defined name whose ref spells its own name", () => {
  it("compiles instead of overflowing the stack", async () => {
    // Found by the property tests in CI: the layout pass followed the name "Sales" inside "'Sales sheet'!$B$2" for ever.
    const r = await buildWorkbook({ title: "Plan", names: [{ name: "Sales", ref: "'Sales sheet'!$B$2" }], sheets: [{ name: "Sales sheet", cells: [{ ref: "B2", value: 3 }, { ref: "C2", formula: "Sales*2" }] }] }, { recalc: "never" });
    expect(r.ok).toBe(true);
  });
});

describe("seed 11 workbooks Excel refused", () => {
  it("chart caches write very small numbers in exponent form", async () => {
    // Found by tooling/office-open-check.mjs (seed 11): the chart's numCache held 1e-300 as a 302-character decimal.
    const r = await buildWorkbook({ sheets: [{ name: "Data", cells: [{ ref: "A2", value: "a" }, { ref: "A3", value: "b" }, { ref: "B2", value: 1e-300 }, { ref: "B3", value: 2 }], charts: [{ type: "column", anchor: "D2", categories: "A2:A3", series: [{ name: "S", values: "B2:B3" }] }] }] }, { recalc: "never" });
    expect(r.ok).toBe(true);
    if (!r.ok) return;
    const chart = await (await JSZip.loadAsync(r.bytes)).file("xl/charts/chart1.xml")!.async("string");
    for (const m of chart.matchAll(/<c:v>([^<]*)<\/c:v>/g)) expect(m[1]!.length, m[1]).toBeLessThanOrEqual(24);
  });

  it("a series name with quotes, brackets or a dollar sign stays literal text", async () => {
    // Found by tooling/office-open-check.mjs (seed 11): the writer turned 'h "[ x ;:$"z6' into a <c:f> range formula.
    const name = 'h "[ x ;:$"z6 m';
    const r = await buildWorkbook({ sheets: [{ name: "Data", cells: [{ ref: "B2", value: 1 }, { ref: "B3", value: 2 }], charts: [{ type: "area", title: "", anchor: "D2", series: [{ name, values: "B2:B3" }] }] }] }, { recalc: "never" });
    expect(r.ok).toBe(true);
    if (!r.ok) return;
    const chart = await (await JSZip.loadAsync(r.bytes)).file("xl/charts/chart1.xml")!.async("string");
    expect(chart).not.toContain("<c:strRef>");
    expect(chart).toContain("<c:v>h &quot;[ x ;:$&quot;z6 m</c:v>");
  });

  it("a formula that starts or ends with an operator is a spec error", async () => {
    // Found by tooling/office-open-check.mjs (seed 11): "=1+" reached the file and Excel refused it.
    // "==1" too (seed 11): Excel reads the cell as no value at all.
    for (const formula of ["=1+", "=A1*", "=SUM(A1,)&", "= ", "==1", "=*2"]) {
      const r = await buildWorkbook({ sheets: [{ name: "Data", cells: [{ ref: "A1", value: 1 }, { ref: "B1", formula }] }] }, { recalc: "never" });
      expect(r.ok, formula).toBe(false);
      if (!r.ok && r.stage === "spec") expect(r.feedback, formula).toMatch(/incomplete|empty/i);
    }
  });
});

describe("the built-in evaluator from any working directory", () => {
  it("loads IronCalc from the package itself, not only from the cwd", async () => {
    // Found by tooling/office-open-check.mjs (seed 11): run from the repo root, the evaluator resolved IronCalc
    // from the cwd, failed silently, and ="a"&"b" was cached as 0 (a number) instead of "ab".
    const spec = parseWorkbookSpec({ sheets: [{ name: "Data", cells: [{ ref: "A1", value: 2 }, { ref: "C1", formula: '"a"&"b"' }] }] });
    expect(spec.ok).toBe(true);
    if (!spec.ok) return;
    // pnpm sets NODE_PATH for scripts, which hides the problem; a plain `node` run has none.
    const nodePath = process.env.NODE_PATH;
    const cwd = process.cwd();
    delete process.env.NODE_PATH;
    process.chdir(tmpdir());
    try {
      const r = await evaluateWorkbookSpec(spec.spec);
      expect(r?.values.get("Data")?.get("C1")).toBeDefined();
    } finally {
      process.chdir(cwd);
      if (nodePath !== undefined) process.env.NODE_PATH = nodePath;
    }
  });
});

describe("booleans in a summed range", () => {
  it.skipIf(!findOfficeTools())("cached totals match Excel, which leaves TRUE out of SUM and SUBTOTAL over a range", async () => {
    // Found by tooling/office-open-check.mjs (seed 11): LibreOffice has no boolean type and counts TRUE as 1
    // in a range, so a table total cached 1 where Excel computes 1e-300.
    const r = await buildWorkbook(
      { sheets: [{ name: "Data", title: false, cells: [{ ref: "E1", formula: "SUM(A2:A4)" }], tables: [{ at: "A1", columns: [{ header: "Amount", total: "sum" }], rows: [[2], [true], [3]], totalsRow: true }] }] },
      { recalc: "always" },
    );
    expect(r.ok).toBe(true);
    if (!r.ok) return;
    const sheet = await (await JSZip.loadAsync(r.bytes)).file("xl/worksheets/sheet1.xml")!.async("string");
    const cached = (ref: string) => new RegExp(`<c r="${ref}"[^>]*><f>[^<]*</f><v>([^<]*)</v>`).exec(sheet)?.[1];
    expect(cached("E1")).toBe("5");
    expect(cached("A5")).toBe("5");
  }, 120_000);
});

describe("the built-in evaluator with three-digit exponents", () => {
  it("caches results of 1e100 and beyond, and of 1e-300, correctly", async () => {
    // Found by tooling/office-open-check.mjs (seed 11): IronCalc formats E+00 with a three-digit exponent
    // as "E+10100", so SUM over -1.8e308 was cached as 0 and 1e-300 results came back as 0.
    const values = [1e100, -1.5e300, 1e-300, 5];
    const r = await buildWorkbook({ sheets: [{ name: "D", title: false, cells: values.flatMap((value, i) => [{ ref: `A${i + 1}`, value }, { ref: `B${i + 1}`, formula: `A${i + 1}*1` }]) }] }, { recalc: "never" });
    expect(r.ok).toBe(true);
    if (!r.ok) return;
    expect(r.cachedValuesBy).toBe("ironcalc");
    const sheet = await (await JSZip.loadAsync(r.bytes)).file("xl/worksheets/sheet1.xml")!.async("string");
    values.forEach((v, i) => {
      const cached = new RegExp(`<c r="B${i + 1}"[^>]*><f>[^<]*</f><v>([^<]*)</v>`).exec(sheet)?.[1];
      expect(Number(cached), `B${i + 1}`).toBeCloseTo(v, -Math.floor(Math.log10(Math.abs(v))) + 10);
    });
  });
});

describe("a note in the last row and column", () => {
  it.skipIf(!findOfficeTools())("recalculates in LibreOffice instead of hanging it", async () => {
    // Found by tooling/office-open-check.mjs (seed 11): LibreOffice hangs on a comment at XFD1048576.
    // Recalculation does not need the notes, so the copy sent to LibreOffice has none.
    const r = await buildWorkbook({ sheets: [{ name: "D", title: false, cells: [{ ref: "A1", value: 2 }, { ref: "B1", formula: "A1*3" }, { ref: "XFD1048576", value: 1, note: "corner" }] }] }, { recalc: "always", timeoutMs: 20_000 });
    expect(r.ok).toBe(true);
    if (!r.ok) return;
    expect(r.recalculated).toBe(true);
    const zip = await JSZip.loadAsync(r.bytes);
    expect(Object.keys(zip.files).some((n) => /comments\d+\.xml$/.test(n))).toBe(true);
  }, 60_000);
});

describe("a merge over a table", () => {
  it("is left out of the file, so Excel opens it", async () => {
    // Found by tooling/office-open-check.mjs (seeds 23 and 41): a merge that crosses a table makes Excel refuse
    // the file. The review keeps flagging it (W7); the compiler no longer writes it.
    const r = await buildWorkbook({ sheets: [{ name: "D", title: false, cells: [], merges: ["C2:E3", "F1:G1"], tables: [{ at: "A3", columns: [{ header: "a" }, { header: "b" }, { header: "c" }], rows: [[1, 2, 3]] }] }] }, { recalc: "never" });
    expect(r.ok).toBe(true);
    if (!r.ok) return;
    const sheet = await (await JSZip.loadAsync(r.bytes)).file("xl/worksheets/sheet1.xml")!.async("string");
    expect([...sheet.matchAll(/<mergeCell ref="([^"]*)"/g)].map((m) => m[1])).toEqual(["F1:G1"]);
  });
});

describe("sheet notes at the bottom of the grid", () => {
  it("a sheet that uses the last rows still builds; notes that cannot fit under it are left out", async () => {
    // Found by the fuzz test: a chart over placeholder inputs adds a waiting note, and the note row fell past row 1 048 576.
    const spec = { title: "Edge", sheets: [{ name: "Data", notes: ["Read me"], cells: [{ ref: "B2", value: 1 }, { ref: "A1048575", value: "near the end" }] }] };
    const r = await buildWorkbook(spec, { recalc: "never", evaluate: "never" });
    expect(r.ok).toBe(true);
  });
});

describe("table names the writer drops", () => {
  it("every table name that passes the spec check is in the file", async () => {
    const names = ["Sales", "Q1", "Q1_sales", "FY2026", "Cost2026", "XFD1", "XFE1", "R", "RC", "RCx", "R_1", "R0", "R2D2", "R2_sales", "R1048577_x", "C16384_x", "C16385_x", "C2_costs", "Region1", "TRUE", "TRUEX", "Table_Q1", "\u00c1rak"];
    const refused: string[] = [];
    for (const name of names) {
      const r = await buildWorkbook({ sheets: [{ name: "Plan", cells: [], tables: [{ name, at: "A1", columns: [{ header: "Item" }, { header: "Sum" }], rows: [["a", 1]] }] }] }, { recalc: "never", evaluate: "never" });
      if (!r.ok) {
        refused.push(name);
        continue;
      }
      const table = (await (await JSZip.loadAsync(r.bytes)).file("xl/tables/table1.xml")?.async("string")) ?? "";
      expect(table, name).toContain(`displayName="${name}"`);
    }
    expect(refused).toEqual(["Q1", "FY2026", "XFD1", "R", "RC", "R0", "R2D2", "R2_sales", "C16384_x", "C2_costs", "TRUE"]);
  });

  it("a table without a name keeps clear of the named ones", async () => {
    const table = (name?: string) => ({ ...(name ? { name } : {}), at: "A1", columns: [{ header: "Item" }, { header: "Sum" }], rows: [["a", 1]] });
    const build = (first: string) =>
      buildWorkbook({ sheets: [{ name: "Plan", cells: [], tables: [table(first)] }, { name: "Actual", cells: [], tables: [table()] }] }, { recalc: "never", evaluate: "never" });
    const clash = await build("Table2");
    expect(clash.ok).toBe(false);
    if (!clash.ok) expect(clash.feedback).toContain('The table name "Table2" is already used by sheets[1].tables[0]');
    expect((await build("Table1")).ok).toBe(true);
  });
});

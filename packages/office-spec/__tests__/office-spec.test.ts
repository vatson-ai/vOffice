import { zodSchema } from "ai";
import { describe, expect, it } from "vitest";
import {
  DESIGN_RULES,
  DeckSpecSchema,
  DocumentSpecSchema,
  EXAMPLE_DECK_SPEC,
  EXAMPLE_WORKBOOK_SPEC,
  type SpecIssue,
  WorkbookSpecSchema,
  formatIssues,
  parseDeckSpec,
  parseQualifiedRange,
  parseRangeRef,
  parseWorkbookSpec,
  indexToColumn,
  columnToIndex,
  quoteSheetName,
  statFigureLength,
} from "../src";

const clone = <T>(v: T): T => structuredClone(v);
const errors = (issues: SpecIssue[]) => issues.filter((i) => i.severity === "error");
const issuesOf = (r: ReturnType<typeof parseWorkbookSpec> | ReturnType<typeof parseDeckSpec>) =>
  r.ok ? r.warnings : r.issues;

describe("refs", () => {
  it("round-trips column letters at the edges", () => {
    for (const [i, l] of [
      [0, "A"],
      [25, "Z"],
      [26, "AA"],
      [701, "ZZ"],
      [702, "AAA"],
      [16_383, "XFD"],
    ] as const) {
      expect(indexToColumn(i)).toBe(l);
      expect(columnToIndex(l)).toBe(i);
    }
  });

  it("parses qualified ranges with quoted HU sheet names", () => {
    expect(parseQualifiedRange("'Értékesítés'!$D$2:$D$13")).toEqual({
      sheet: "Értékesítés",
      start: { row: 1, col: 3 },
      end: { row: 12, col: 3 },
    });
    expect(parseQualifiedRange("'O''Brien adatai'!A1")?.sheet).toBe("O'Brien adatai");
    expect(parseQualifiedRange("Terv!A1:B2")?.sheet).toBe("Terv");
    expect(parseRangeRef("C9:A1")).toEqual({ start: { row: 0, col: 0 }, end: { row: 8, col: 2 } });
    expect(parseRangeRef("XFE1")).toBeNull();
    expect(quoteSheetName("Terv")).toBe("Terv");
    expect(quoteSheetName("Értékesítés 2026")).toBe("'Értékesítés 2026'");
  });
});

describe("WorkbookSpec", () => {
  it("accepts the reference workbook, fills ids and strips '=' from formulas", () => {
    const r = parseWorkbookSpec(EXAMPLE_WORKBOOK_SPEC);
    if (!r.ok) throw new Error(formatIssues(r.issues));
    expect(r.warnings).toEqual([]);
    expect(r.spec.version).toBe(1);
    expect(r.spec.sheets.map((s) => s.id)).toEqual(["sheet-1", "sheet-2"]);
    expect(r.spec.sheets[1].tables?.[0].id).toBe("table-1");
    expect(r.spec.sheets[1].charts?.[0].id).toBe("chart-1");
    expect(r.spec.sheets[1].cells.find((c) => c.ref === "G2")?.formula).toBe("AVERAGE(E2:E7)");
    expect(r.spec.styles?.[0]).toMatchObject({ id: "usd" });
    // colour normalisation
    expect(r.spec.sheets[0].tabColor).toBe("1F4E79");
  });

  it("keeps model-chosen ids and does not collide with them", () => {
    const spec = clone(EXAMPLE_WORKBOOK_SPEC);
    spec.sheets[1].id = "sheet-1";
    const r = parseWorkbookSpec(spec);
    if (!r.ok) throw new Error(formatIssues(r.issues));
    expect(r.spec.sheets.map((s) => s.id)).toEqual(["sheet-2", "sheet-1"]);
  });

  it("rejects bad sheet names and a cell with both value and formula at schema level", () => {
    const spec = clone(EXAMPLE_WORKBOOK_SPEC);
    spec.sheets[0].name = "Feltevések: 2026/I";
    spec.sheets[0].cells?.push({ ref: "C3", value: 1, formula: "B3*2" });
    const r = parseWorkbookSpec(spec);
    expect(r.ok).toBe(false);
    const text = formatIssues(issuesOf(r));
    expect(text).toContain("sheets[0].name");
    expect(text).toContain("either a value or a formula");
  });

  it("catches the formula mistakes models make", () => {
    const spec = clone(EXAMPLE_WORKBOOK_SPEC);
    spec.sheets[1].cells?.push(
      { ref: "G10", formula: "SZUM(E2:E7)" },
      { ref: "G11", formula: "SUM(E2;E7)" },
      { ref: "G12", formula: "'Összesítő'!B2*2" },
      { ref: "G13", formula: "ROUND(E2,0" },
      { ref: "G14", formula: 'IF(E2>0,"Nyereség; jó","Veszteség")' },
    );
    const r = parseWorkbookSpec(spec);
    expect(r.ok).toBe(false);
    const errs = errors(issuesOf(r));
    const at = (ref: string) => errs.filter((e) => e.path === `sheets[1].cells[${1 + ["G10", "G11", "G12", "G13", "G14"].indexOf(ref) + 1}].formula`);
    expect(at("G10")[0].message).toContain("SUM()");
    expect(at("G11")[0].message).toContain("','");
    expect(at("G12")[0].message).toContain('"Összesítő"');
    expect(at("G13")[0].message).toContain("parentheses");
    // a ';' inside a string literal is fine
    expect(at("G14")).toEqual([]);
  });

  it("refuses a formula that links to another program, but not a | inside a string or a quoted sheet name", () => {
    const spec = clone(EXAMPLE_WORKBOOK_SPEC);
    const at = spec.sheets[1].cells?.length ?? 0;
    spec.sheets[1].cells?.push({ ref: "G20", formula: "cmd|' /C calc'!A0" }, { ref: "G21", formula: 'CONCAT("a|b","c")' }, { ref: "G22", formula: "SUM('Q1|Q2'!A1:A3)" });
    const errs = errors(issuesOf(parseWorkbookSpec(spec)));
    expect(errs.filter((e) => e.path === `sheets[1].cells[${at}].formula`)[0].message).toContain("another program");
    expect(errs.filter((e) => e.path === `sheets[1].cells[${at + 1}].formula`)).toEqual([]);
    expect(errs.filter((e) => e.path === `sheets[1].cells[${at + 2}].formula` && e.message.includes("another program"))).toEqual([]);
  });

  it("catches cross-reference and layout errors", () => {
    const spec = clone(EXAMPLE_WORKBOOK_SPEC);
    spec.names?.push({ name: "AB12", ref: "'Nincs ilyen'!$A$1" });
    spec.sheets[0].cells?.push({ ref: "B3", value: 1 }, { ref: "C1", value: "x", style: "nincs" });
    spec.sheets[1].cells?.push({ ref: "B3", value: 7 });
    spec.sheets[1].tables?.[0].rows.push(["2026. júl.", 1]);
    spec.sheets[1].charts?.[0].series.push({ name: "Rossz", values: "Plan!$C$2:$C$9" });
    spec.sheets[1].merges = ["H1:I1", "I1:J1"];
    spec.sheets[0].validations?.push({ range: "B5", type: "list" });
    const r = parseWorkbookSpec(spec);
    expect(r.ok).toBe(false);
    const text = formatIssues(errors(issuesOf(r)));
    expect(text).toContain('names[3].name: "AB12" looks like a cell reference');
    expect(text).toContain('Sheet "Nincs ilyen" does not exist');
    expect(text).toContain("Cell B3 is defined twice");
    expect(text).toContain('Unknown style id "nincs"');
    expect(text).toMatch(/Cell B3 lies inside table "[^"]+" \(/);
    expect(text).toContain("Row has 2 cells, the table has 5 columns (");
    expect(text).toContain("Series has 8 cells, categories have 6");
    expect(text).toContain("sheets[1].merges[1]: Overlaps sheets[1].merges[0]");
    expect(text).toContain("list validation needs values");
  });

  it("says how to fix a cell inside a table: a repeated header goes, other cells move into rows or out of the range", () => {
    const r = parseWorkbookSpec({
      sheets: [
        {
          name: "S",
          cells: [
            { ref: "A8", value: "Rep", role: "header" },
            { ref: "B10", value: 5 },
          ],
          tables: [{ name: "Commission", at: "A8", columns: [{ header: "Rep" }, { header: "Sales" }], rows: [["Dana", 1], ["Eli", 2], ["Gus", 3]] }],
        },
      ],
    });
    const text = formatIssues(errors(issuesOf(r)));
    expect(text).toContain('Cell A8 repeats the header "Rep" of table "Commission" (A8:B11, header row 8, data rows 9-11); the table writes its own header row from columns[].header: delete this cell');
    expect(text).toContain('Cell B10 lies inside table "Commission" (A8:B11, header row 8, data rows 9-11): put its value in sheets[0].tables[0].rows[1][1], or move the cell below row 11');
  });

  const onSheet = (extra: object) =>
    parseWorkbookSpec({
      sheets: [{ name: "S", cells: [{ ref: "A1", value: "Jan" }, { ref: "A2", value: "Feb" }, { ref: "B1", value: 5 }, { ref: "B2", value: 7 }], ...extra }],
    });
  const chartAt = (anchor: string, size: object = {}) => ({ charts: [{ type: "column", anchor, categories: "A1:A2", series: [{ values: "B1:B2" }], ...size }] });
  const tableAt = (at: string, rows: number) => ({ tables: [{ at, columns: [{ header: "a" }, { header: "b" }], rows: Array.from({ length: rows }, () => [1, 2]) }] });

  it.each([
    ["a chart past the last column", chartAt("ZZZ1"), "charts[0].anchor"],
    ["a chart past the last row", chartAt("A9999999"), "charts[0].anchor"],
    ["a chart that starts inside the grid and ends right of it", chartAt("XFD1"), "charts[0].anchor"],
    ["a chart that starts inside the grid and ends below it", chartAt("D1048570"), "charts[0].anchor"],
    ["a sparkline", { sparklines: [{ at: "ZZZ1", range: "B1:B2" }] }, "sparklines[0].at"],
    ["a column width", { columns: [{ col: "ZZZ", width: 10 }] }, "columns[0].col"],
    ["a conditional format", { conditionalFormats: [{ range: "ZZZ1:ZZZ5", rule: { type: "dataBar", color: "FF0000" } }] }, "conditionalFormats[0].range"],
    ["a validation", { validations: [{ range: "B1:B9999999", type: "whole", min: 1, max: 2 }] }, "validations[0].range"],
    ["a table that ends right of the grid", tableAt("XFD1", 2), "tables[0].at"],
    ["a table that ends below the grid", tableAt("D1048575", 5), "tables[0].at"],
    ["an empty table whose totals row ends below the grid", { tables: [{ at: "D1048575", columns: [{ header: "a" }], rows: [], totalsRow: true }] }, "tables[0].at"],
  ])("reports %s outside the sheet grid", (_, extra, path) => {
    const r = onSheet(extra);
    expect(r.ok).toBe(false);
    const errs = errors(issuesOf(r));
    expect(errs.map((e) => e.path)).toEqual([`sheets[0].${path}`]);
    expect(errs[0]!.message).toContain("XFD1048576");
  });

  it("accepts parts that end on the last column or row", () => {
    for (const extra of [
      chartAt("XEW1"),
      chartAt("A1048562"),
      tableAt("XFC1", 2),
      tableAt("D1048574", 2),
      { columns: [{ col: "XFD", width: 10 }, { col: "xfd", hidden: true }], sparklines: [{ at: "XFD1", range: "B1:B2" }], validations: [{ range: "XFD1:XFD1048576", type: "whole", min: 1 }] },
    ]) {
      expect(issuesOf(onSheet(extra))).toEqual([]);
    }
  });

  const namedTable = (name?: string, at = "D1") => ({ ...(name ? { name } : {}), at, columns: [{ header: "a" }, { header: "b" }], rows: [[1, 2]] });

  it.each(["Q1", "FY2026", "r1", "R", "C5", "R1C1", "R2D2", "R2_sales", "C2_costs", "TRUE", "false"])("refuses the table name and the defined name %s, which the file would lose", (name) => {
    const table = errors(issuesOf(onSheet({ tables: [namedTable(name)] })));
    expect(table.map((e) => e.path)).toEqual(["sheets[0].tables[0].name"]);
    expect(table[0]!.message).toContain(`"${name}"`);
    const cell = { name: "S", cells: [{ ref: "A1", value: 1 }] };
    const defined = errors(issuesOf(parseWorkbookSpec({ sheets: [cell], names: [{ name, ref: "S!$A$1" }] })));
    expect(defined.map((e) => e.path)).toEqual(["names[0].name"]);
    // The name it suggests must pass the same check.
    const [, tableFix] = /such as "([^"]+)"/.exec(table[0]!.message)!;
    const [, nameFix] = /such as "([^"]+)"/.exec(defined[0]!.message)!;
    expect(issuesOf(onSheet({ tables: [namedTable(tableFix)] }))).toEqual([]);
    expect(issuesOf(parseWorkbookSpec({ sheets: [cell], names: [{ name: nameFix!, ref: "S!$A$1" }] }))).toEqual([]);
  });

  it("accepts table names that only start like a cell reference", () => {
    for (const name of ["Sales", "Q1_sales", "Region1", "Cost2026", "R_1", "RCx", "TRUEX", "Árak"]) {
      expect(issuesOf(onSheet({ tables: [namedTable(name)] }))).toEqual([]);
    }
  });

  it("refuses a table name that is already in use", () => {
    const sheet = (name: string, tables: object[]) => ({ name, cells: [{ ref: "A1", value: 1 }], tables });
    const paths = (spec: object) => errors(issuesOf(parseWorkbookSpec(spec))).map((e) => e.path);
    expect(paths({ sheets: [sheet("S", [namedTable("Sales")]), sheet("T", [namedTable("sales")])] })).toEqual(["sheets[1].tables[0].name"]);
    expect(paths({ sheets: [sheet("S", [namedTable("Sales")])], names: [{ name: "Sales", ref: "S!$A$1" }] })).toEqual(["sheets[0].tables[0].name"]);
    // A table without a name gets Table1, Table2, ... by its position in the workbook.
    expect(paths({ sheets: [sheet("S", [namedTable("Table2")]), sheet("T", [namedTable()])] })).toEqual(["sheets[0].tables[0].name"]);
    expect(paths({ sheets: [sheet("S", [namedTable("Table1")]), sheet("T", [namedTable()])] })).toEqual([]);
  });

  it("first-call errors from the runs show the shape that fixes them", () => {
    const r = parseWorkbookSpec({
      names: [{ name: "N1", ref: "S!$B$2" }],
      sheets: [
        {
          name: "S",
          cells: [{ ref: "B2", value: 1, style: "bold" }],
          tables: [{ at: "D1", columns: [{ header: "Line" }, { header: "Budget" }], rows: [["Rent"]] }],
        },
      ],
    });
    const text = formatIssues(errors(issuesOf(r)));
    expect(text).toContain('Unknown style id "bold"; no styles are defined. Give the style inline instead: "style": { "bold": true }, or define { "id": "bold", ... } in styles');
    expect(text).toContain('"N1" looks like a cell reference; pick a name that does not, such as "N1_value" or "Rate"');
    expect(text).toContain('Row has 1 cell, the table has 2 columns (Line, Budget): give one value per column, null for an empty cell, e.g. ["Rent", null]');
  });

  it("a structured reference to a column the table does not have says the right spelling", () => {
    const r = parseWorkbookSpec({
      sheets: [
        {
          name: "S",
          tables: [
            {
              name: "BudgetActual",
              at: "A1",
              columns: [{ header: "Cost line" }, { header: "Budget (EUR)" }, { header: "Actual (EUR)" }, { header: "Variance (EUR)" }],
              rows: [["Rent", 1, 2, { formula: "[@Actual]-[@[Budget (EUR)]]" }]],
            },
          ],
        },
      ],
    });
    const text = formatIssues(errors(issuesOf(r)));
    expect(text).toContain('[@Actual] names no column of table "BudgetActual"; write [@[Actual (EUR)]] (columns: Cost line, Budget (EUR), Actual (EUR), Variance (EUR))');
    expect(text).not.toContain("[@[Budget (EUR)]] names no column");
  });

  it("a range over several blocks or a wrong sheet name says the one-block form and the sheets there are", () => {
    const r = parseWorkbookSpec({
      sheets: [
        {
          name: "Marketing budget 2028",
          cells: [{ ref: "A1", value: "Q1" }, { ref: "B1", value: 1 }],
          charts: [{ type: "column", anchor: "D2", categories: "'Marketing budget 2028'!$A$1:$A$1", series: [{ values: "'Marketing budget 2028'!$B$3:$E$3, 'Marketing budget 2028'!$B$5:$E$5" }] }],
        },
      ],
    });
    const text = formatIssues(errors(issuesOf(r)));
    expect(text).toContain("one block per range, such as 'Marketing budget 2028'!$B$3:$E$3; for two rows use two series");
    expect(text).toContain('sheets are: "Marketing budget 2028"');
  });

  it("normalises formulas: an unquoted sheet name with a dash is quoted, a table column gets its header's exact case", () => {
    const r = parseWorkbookSpec({
      sheets: [
        { name: "Break-even", cells: [{ ref: "A1", value: "Price" }, { ref: "B1", value: 35 }] },
        {
          name: "Volumes",
          cells: [{ ref: "A1", formula: "Break-even!B1*2" }],
          tables: [{ name: "T", at: "A3", columns: [{ header: "Start time" }, { header: "Hours" }], rows: [[2, { formula: "[@[start time]]*2+T[start TIME]" }]] }],
          charts: [{ type: "column", anchor: "E2", categories: "Break-even!A1:A1", series: [{ values: "Break-even!B1:B1" }] }],
        },
      ],
    });
    expect(r.ok).toBe(true);
    if (!r.ok) return;
    expect(r.spec.sheets[1].cells[0].formula).toBe("'Break-even'!B1*2");
    expect(r.spec.sheets[1].tables![0].rows[0][1]).toEqual({ formula: "[@[Start time]]*2+T[Start time]" });
    expect(r.spec.sheets[1].charts![0].series[0].values).toBe("'Break-even'!B1:B1");
  });

  it("warns on numbers stored as text but keeps years and codes", () => {
    const spec = clone(EXAMPLE_WORKBOOK_SPEC);
    spec.sheets[0].cells?.push(
      { ref: "D1", value: "12 500 Ft" },
      { ref: "D2", value: "1 234 567" },
      { ref: "D3", value: "42%" },
      { ref: "D4", value: "2026" },
      { ref: "D5", value: "12345678-2-42" },
    );
    const r = parseWorkbookSpec(spec);
    if (!r.ok) throw new Error(formatIssues(r.issues));
    expect(r.warnings.map((w) => w.path)).toEqual([
      "sheets[0].cells[7].value",
      "sheets[0].cells[8].value",
      "sheets[0].cells[9].value",
    ]);
  });
});

describe("DeckSpec", () => {
  it("accepts the reference deck with all ten slide kinds and applies theme defaults", () => {
    const r = parseDeckSpec(EXAMPLE_DECK_SPEC);
    if (!r.ok) throw new Error(formatIssues(r.issues));
    expect(r.warnings).toEqual([]);
    expect(new Set(r.spec.slides.map((s) => s.kind)).size).toBe(10);
    expect(r.spec.slides.map((s) => s.id)).toEqual(Array.from({ length: 10 }, (_, i) => `slide-${i + 1}`));
    expect(r.spec.theme.colors).toEqual({
      ink: "1F2937",
      paper: "FFFFFF",
      accent: "0F766E",
      accent2: "D97706",
      muted: "6B7280",
    });
    expect(r.spec.aspect).toBe("16:9");
    expect(r.spec.slideNumbers).toBe(true);
  });

  it("fills every theme default when the deck has no theme", () => {
    const r = parseDeckSpec({ title: "Plain", slides: [{ kind: "title", title: "Plain" }] });
    if (!r.ok) throw new Error(formatIssues(r.issues));
    expect(r.spec.theme).toEqual({
      headFont: "Calibri",
      bodyFont: "Calibri",
      colors: { ink: "1F2937", paper: "FFFFFF", accent: "1F3A5F", accent2: "C2410C", muted: "6B7280" },
    });
  });

  it("rejects unknown slide kinds and ragged data", () => {
    const bad = clone(EXAMPLE_DECK_SPEC);
    (bad.slides as unknown[]).push({ kind: "wordcloud", title: "x" });
    expect(parseDeckSpec(bad).ok).toBe(false);

    const ragged = clone(EXAMPLE_DECK_SPEC);
    const table = ragged.slides[4];
    const chart = ragged.slides[5];
    if (table.kind !== "table" || chart.kind !== "chart") throw new Error("fixture order changed");
    table.rows.push(["Szeged", 21.6]);
    chart.chart.series[0].values.pop();
    ragged.slides[1].id = "dup";
    ragged.slides[2].id = "dup";
    const r = parseDeckSpec(ragged);
    expect(r.ok).toBe(false);
    const text = formatIssues(errors(issuesOf(r)));
    expect(text).toContain("slides[4].rows[4]: Row has 2 cells, the table has 4 columns (");
    expect(text).toContain('Series "Capital" has 3 values, there are 4 categories');
    expect(text).toContain('Duplicate slide id "dup"');
  });

  it("warns, without failing, on crowded slides", () => {
    const crowded = clone(EXAMPLE_DECK_SPEC);
    crowded.slides[2] = {
      kind: "bullets",
      title: "Egy nagyon hosszú cím, amely biztosan nem fér el egyetlen sorban a dián",
      bullets: Array.from({ length: 8 }, (_, i) => `Pont ${i + 1}: ${"szöveg ".repeat(12)}`),
    };
    const r = parseDeckSpec(crowded);
    if (!r.ok) throw new Error(formatIssues(r.issues));
    const paths = r.warnings.map((w) => w.path);
    expect(paths).toContain("slides[2].title");
    expect(paths).toContain("slides[2].bullets");
  });
});

describe("stat values", () => {
  it("caps the figure, not its unit", () => {
    expect(statFigureLength("48,2 mil. Kč")).toBe(4);
    expect(statFigureLength("1 250 MFt")).toBe(5);
    expect(statFigureLength("17,6 %")).toBe(4);
    expect(statFigureLength("€ 3,5 mil.")).toBe(3);
    expect(statFigureLength("2,4 mlrd. EUR")).toBe(3);
    // No digit, or words after the figure: the whole value counts.
    expect(statFigureLength("Kiemelkedő")).toBe(10);
    expect(statFigureLength("12 a negyedévben vállalt")).toBe(24);
  });

  it("warns on a long figure but not on a natural figure with its unit", () => {
    const deck = clone(EXAMPLE_DECK_SPEC);
    deck.slides[2] = {
      kind: "stat",
      title: "Čtvrtletí v číslech",
      stats: [
        { value: "48,2 mil. Kč", caption: "tržby za čtvrtletí" },
        { value: "1 250 MFt", caption: "áfaalap" },
        { value: "123 456 789 Ft", caption: "túl hosszú szám" },
      ],
    };
    const r = parseDeckSpec(deck);
    if (!r.ok) throw new Error(formatIssues(r.issues));
    const stat = r.warnings.filter((w) => w.path.startsWith("slides[2].stats"));
    expect(stat.map((w) => w.path)).toEqual(["slides[2].stats[2].value"]);
  });
});

describe("structured output", () => {
  it("both schemas convert to JSON Schema through the AI SDK", async () => {
    const deck = (await zodSchema(DeckSpecSchema).jsonSchema) as { properties: Record<string, unknown> };
    expect(Object.keys(deck.properties)).toEqual(expect.arrayContaining(["slides", "theme", "lang"]));
    const wb = (await zodSchema(WorkbookSpecSchema).jsonSchema) as { properties: Record<string, unknown> };
    expect(Object.keys(wb.properties)).toEqual(expect.arrayContaining(["sheets", "names", "styles"]));
  });

  it("the schema JSON stays compact enough for a tool definition", async () => {
    // Guard against an accidental blow-up (e.g. a recursive or duplicated subschema).
    const wb = JSON.stringify(await zodSchema(WorkbookSpecSchema).jsonSchema).length;
    const deck = JSON.stringify(await zodSchema(DeckSpecSchema).jsonSchema).length;
    expect(wb).toBeLessThan(40_000);
    expect(deck).toBeLessThan(40_000);
    console.info(`json schema size: workbook ${wb} chars, deck ${deck} chars`);
  });
});

describe("text shown to models is English", () => {
  /** Every `description` string in a JSON schema, depth first. */
  function descriptions(node: unknown, out: string[] = []): string[] {
    if (Array.isArray(node)) for (const n of node) descriptions(n, out);
    else if (node && typeof node === "object") {
      for (const [key, value] of Object.entries(node)) {
        if (key === "description" && typeof value === "string") out.push(value);
        else descriptions(value, out);
      }
    }
    return out;
  }
  // Letters outside ASCII (accents, other scripts) mark a non-English example.
  const NON_ASCII_LETTER = /[\u00C0-\u024F\u0370-\u052F]/;

  it("schema descriptions and design rules use English examples", async () => {
    const texts = [
      ...descriptions(await zodSchema(WorkbookSpecSchema).jsonSchema),
      ...descriptions(await zodSchema(DeckSpecSchema).jsonSchema),
      ...descriptions(await zodSchema(DocumentSpecSchema).jsonSchema),
      ...DESIGN_RULES.flatMap((r) => [r.title, r.rule]),
    ];
    expect(texts.length).toBeGreaterThan(40);
    expect(texts.filter((t) => NON_ASCII_LETTER.test(t))).toEqual([]);
  });
});

import { findOfficeTools, offCentreSlides, pdfWords, renderToPngs, RULE_MIN_CLEARANCE_PT, ruleClearance, workbookLayoutScan } from "@vatsonai/office-render";
import { type DeckSpecInput, type DocumentSpecInput, parseDeckSpec, parseDocumentSpec, parseWorkbookSpec, type WorkbookSpecInput } from "@vatsonai/office-spec";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { balanceLists, centreOffset, chartTitlePt, columnDecimals, compileDeck, compileDocument, compileWorkbook, csvText, textWidth } from "../src";
import { documentTableWidths, keepWithNextRows } from "../src/docx/compile";
import { legendInSeriesOrder } from "../src/xlsx/post-pass";
import { fitLabels, wrapLines } from "../src/xlsx/label-fit";
import { boardUpdate, budgetVsActual, meetingMinutes, quarterlyUpdate } from "./gallery-specs";

// Defects the example gallery's LibreOffice previews showed, each reproduced
// from the gallery spec that showed it.

const tools = findOfficeTools();
const withLibreOffice = it.skipIf(!tools);
const EMU_PER_IN = 914_400;

async function compile(input: DeckSpecInput) {
  const parsed = parseDeckSpec(input);
  if (!parsed.ok) throw new Error(JSON.stringify(parsed.issues));
  return compileDeck(parsed.spec);
}

/** The content-slide layout: the one that holds the title placeholder and the accent rule. */
async function contentLayout(bytes: Uint8Array): Promise<string> {
  const zip = await JSZip.loadAsync(bytes);
  for (const name of Object.keys(zip.files).filter((n) => /^ppt\/slideLayouts\/slideLayout\d+\.xml$/.test(n))) {
    const xml = await zip.file(name)!.async("string");
    if (/<p:ph\b[^>]*type="title"/.test(xml) && /prst="rect"/.test(xml)) return xml;
  }
  throw new Error("no content layout");
}

/** Box of every `<p:sp>` in a part, in inches, with whether it is the title placeholder. */
function shapeBoxes(xml: string) {
  return [...xml.matchAll(/<p:sp>[\s\S]*?<\/p:sp>/g)].map((m) => {
    const x = /<a:off x="(\d+)" y="(\d+)"\/><a:ext cx="(\d+)" cy="(\d+)"\/>/.exec(m[0])!;
    const [x0, y0, w, h] = x.slice(1).map((v) => Number(v) / EMU_PER_IN);
    return { title: /<p:ph\b[^>]*type="title"/.test(m[0]), rule: /prst="rect"/.test(m[0]) && h < 0.1, x0, y0, y1: y0 + h, w };
  });
}

describe("deck title rule", () => {
  it("sits a clear gap below the bottom-anchored title box, so descenders do not touch it", async () => {
    const { bytes } = await compile(quarterlyUpdate);
    const shapes = shapeBoxes(await contentLayout(bytes));
    const title = shapes.find((s) => s.title)!;
    const rule = shapes.find((s) => s.rule)!;
    // The title's last line ends at the box bottom (descenders included); the rule starts 0.12 in lower.
    expect(rule.y0 - title.y1).toBeGreaterThanOrEqual(0.12 - 1e-6);
    // The rule still sits above the body area (1.55 in).
    expect(rule.y1).toBeLessThanOrEqual(1.55);
  });

  withLibreOffice("leaves at least 6 pt between the rendered 'q' of 'The quarter...' and the rule", async () => {
    const { bytes } = await compile(quarterlyUpdate);
    const rule = shapeBoxes(await contentLayout(bytes)).find((s) => s.rule)!;
    const { pdf } = await renderToPngs(bytes, "pptx", { tools: tools!, dpi: 30 });
    const pages = await pdfWords(pdf, tools!);
    // Slides 2 to 5 are content slides ("The quarter in three numbers" has the q).
    for (const page of pages.slice(1)) {
      const clear = ruleClearance(page, { x0: rule.x0 * 72, x1: (rule.x0 + rule.w) * 72, y0: rule.y0 * 72 });
      expect(clear).not.toBeNull();
      expect(clear!).toBeGreaterThanOrEqual(RULE_MIN_CLEARANCE_PT);
    }
  });
});

/** Top of every text shape on a slide, in inches, keyed by its first text run. */
async function textTops(bytes: Uint8Array, slide: number): Promise<Map<string, number>> {
  const xml = (await (await JSZip.loadAsync(bytes)).file(`ppt/slides/slide${slide}.xml`)?.async("string")) ?? "";
  const out = new Map<string, number>();
  for (const m of xml.matchAll(/<p:sp>[\s\S]*?<\/p:sp>/g)) {
    const text = /<a:t>([^<]*)<\/a:t>/.exec(m[0])?.[1];
    const y = /<a:off x="\d+" y="(\d+)"\/>/.exec(m[0])?.[1];
    if (text && y) out.set(text, Number(y) / EMU_PER_IN);
  }
  return out;
}

describe("deck bullet and two-column balance", () => {
  it("centres a short list in the body area and spreads its bullets; a long list stays at the top", async () => {
    // Body area 1.55..6.75 in (5.2 in). Three short bullets were pinned at 1.55 in.
    const { bytes } = await compile(quarterlyUpdate);
    const bullets = await textTops(bytes, 5);
    expect(bullets.get("Hire a second mechanic before November")!).toBeGreaterThan(2.5);
    const two = await textTops(bytes, 4);
    // Both headings move down together.
    expect(two.get("Worked")!).toBeGreaterThan(2.2);
    expect(two.get("Worked")).toBeCloseTo(two.get("Did not work")!, 6);
    const [short] = balanceLists([["One", "Two", "Three"]], { w: 12, h: 5.2 }, [22, 20, 18, 16]);
    expect(short.spacing).toBeGreaterThan(0.5);
    expect(short.heightIn).toBeLessThanOrEqual(0.6 * 5.2);

    const long = Array.from({ length: 11 }, (_, i) => `Point ${i + 1}: a sentence long enough to wrap onto a second line of the slide body at the top size`);
    const [full] = balanceLists([long], { w: 12, h: 5.2 }, [22, 20, 18, 16]);
    expect(full.spacing).toBe(0.5);
    expect(centreOffset(5.2, full.heightIn)).toBeLessThan(0.3);
    expect(centreOffset(5.2, Number.POSITIVE_INFINITY)).toBe(0);
  });

  withLibreOffice("renders bullet and two-column slides with about equal space above and below the list", async () => {
    for (const spec of [quarterlyUpdate, boardUpdate]) {
      const { bytes } = await compile(spec);
      const { pdf } = await renderToPngs(bytes, "pptx", { tools: tools!, dpi: 30 });
      const kinds = (spec.slides ?? []).map((sl) => sl.kind);
      expect(offCentreSlides(kinds, await pdfWords(pdf, tools!))).toEqual([]);
    }
  });
});

describe("deck table numbers", () => {
  it("gives every number in a column the same decimals: 4.0 under 4.2, not 4", async () => {
    const { bytes } = await compile(boardUpdate);
    const xml = (await (await JSZip.loadAsync(bytes)).file("ppt/slides/slide2.xml")?.async("string")) ?? "";
    const rows = [...xml.matchAll(/<a:tr\b[\s\S]*?<\/a:tr>/g)].map((r) => [...r[0].matchAll(/<a:t>([^<]*)<\/a:t>/g)].map((m) => m[1]));
    expect(rows[3]).toEqual(["Operating costs (USD m)", "4.2", "4.0", "-0.2"]);
    // Text cells stay as written.
    expect(rows[2]).toEqual(["Gross margin", "34%", "33%", "-1 pt"]);
    expect(columnDecimals([[1, 2.5, "x"], [3.125, 7, null], [2, 1e21, "4.25"]], 3)).toEqual([2, 1, 0]);
  });
});

function workbookSpec(input: WorkbookSpecInput) {
  const parsed = parseWorkbookSpec(input);
  if (!parsed.ok) throw new Error(JSON.stringify(parsed.issues));
  return parsed.spec;
}

async function sheetXml(bytes: Uint8Array): Promise<string> {
  return (await (await JSZip.loadAsync(bytes)).file("xl/worksheets/sheet1.xml")?.async("string")) ?? "";
}

const colWidth = (xml: string, col: number) => Number(new RegExp(`<col min="${col}" max="\\d+" width="([\\d.]+)"`).exec(xml)?.[1]);

describe("workbook labels outside tables", () => {
  it("widens column A for the threshold label in A3, because B3 holds its value", async () => {
    const spec = workbookSpec(budgetVsActual);
    const xml = await sheetXml(await compileWorkbook(spec));
    // The spec gives column A width 22; the 50-character label needs about 42.
    expect(colWidth(xml, 1)).toBeGreaterThan(38);
    // The title in A1 runs into empty cells and does not widen anything.
    const fit = fitLabels(spec.sheets[0], new Map(), new Map([[0, 22], [1, 12], [2, 12], [3, 12], [4, 12], [5, 10]]));
    expect([...fit.widths.keys()]).toEqual([0]);
    expect(fit.wrap.size).toBe(0);
  });

  it("wraps a label too long for the widest column, in a taller row", async () => {
    const long = "Flag threshold: a line is flagged when the variance in percent of the budget is above this value, in either direction";
    const spec = workbookSpec({
      sheets: [{ name: "S", cells: [{ ref: "A2", value: long, role: "label" }, { ref: "B2", value: 0.05, role: "input" }, { ref: "A4", value: long }] }],
    });
    const xml = await sheetXml(await compileWorkbook(spec));
    expect(Math.floor(colWidth(xml, 1))).toBe(50);
    expect(/<row r="2"[^>]*\bht="(\d+)/.exec(xml)?.[1]).toBeDefined();
    expect(Number(/<row r="2"[^>]*\bht="([\d.]+)"/.exec(xml)![1])).toBeGreaterThan(20);
    // A4 has an empty neighbour: it may run on, so it is not wrapped and its row keeps the default height.
    expect(/<row r="4"[^>]*\bht=/.test(xml)).toBe(false);
    expect(wrapLines("aaa bbb ccc", 7)).toBe(2);
    expect(wrapLines("aaaaaaaaaaaaaaa", 5)).toBe(3);
  });

  withLibreOffice("prints every word of the gallery budget sheet's labels (the layout scan finds no clipped text)", async () => {
    const bytes = await compileWorkbook(workbookSpec(budgetVsActual));
    const { pdf } = await renderToPngs(bytes, "xlsx", { tools: tools!, dpi: 30 });
    expect((await workbookLayoutScan(bytes, pdf, tools!)).clipped).toEqual([]);
  });
});

describe("workbook chart title and legend", () => {
  it("sizes the title to fit the chart width on one line", async () => {
    // Six default columns = 4 in wide: the 30-character title fits at 13 pt, the top of the ladder.
    expect(chartTitlePt("Budget and actual by cost line", 4)).toBe(13);
    expect(chartTitlePt("Budget and actual by cost line for every cost centre in the third quarter", 4)).toBe(10);
    const chart = (await (await JSZip.loadAsync(await compileWorkbook(workbookSpec(budgetVsActual)))).file("xl/charts/chart1.xml")?.async("string")) ?? "";
    // A calm title: regular weight, in the ink colour.
    expect(/<c:title>[\s\S]*?<a:defRPr sz="(\d+)" b="0">/.exec(chart)?.[1]).toBe("1300");
  });

  it("writes clustered bar series in reverse, so the legend reads in the spec's order; columns keep theirs", async () => {
    const chart = (await (await JSZip.loadAsync(await compileWorkbook(workbookSpec(budgetVsActual)))).file("xl/charts/chart1.xml")?.async("string")) ?? "";
    const series = [...chart.matchAll(/<c:ser><c:idx val="(\d+)"\/><c:order val="(\d+)"\/><c:tx><c:v>(\w+)<\/c:v>/g)].map((m) => [m[3], m[1], m[2]]);
    // Name, idx (keeps the colour), order.
    expect(series).toEqual([
      ["Actual", "1", "0"],
      ["Budget", "0", "1"],
    ]);
    const column = chart.replace('<c:barDir val="bar"/>', '<c:barDir val="col"/>');
    expect(legendInSeriesOrder(column)).toBe(column);
    const stacked = chart.replace('<c:grouping val="clustered"/>', '<c:grouping val="stacked"/>');
    expect(legendInSeriesOrder(stacked)).toBe(stacked);
  });

  withLibreOffice("renders the title on one line and the legend as Budget, Actual", async () => {
    const bytes = await compileWorkbook(workbookSpec(budgetVsActual));
    const { pdf } = await renderToPngs(bytes, "xlsx", { tools: tools!, dpi: 30 });
    const [page] = await pdfWords(pdf, tools!);
    const title = page!.words.filter((w) => ["actual", "by", "cost"].includes(w.text));
    expect(title).toHaveLength(3);
    expect(new Set(title.map((w) => Math.round(w.y0))).size).toBe(1);
    // ... and "line", the word that wrapped onto a second line before, sits on the same line.
    expect(page!.words.some((w) => w.text === "line" && Math.abs(w.y0 - title[0]!.y0) < 1)).toBe(true);
    // The legend is the lowest line holding both names.
    const legendY = Math.max(...page!.words.filter((w) => w.text === "Budget").map((w) => w.y0));
    const legend = page!.words.filter((w) => Math.abs(w.y0 - legendY) < 1 && ["Budget", "Actual"].includes(w.text)).sort((a, b) => a.x0 - b.x0);
    expect(legend.map((w) => w.text)).toEqual(["Budget", "Actual"]);
  });
});

async function documentXml(input: DocumentSpecInput): Promise<{ bytes: Uint8Array; xml: string }> {
  const parsed = parseDocumentSpec(input);
  if (!parsed.ok) throw new Error(JSON.stringify(parsed.issues));
  const { bytes } = await compileDocument(parsed.spec);
  return { bytes, xml: (await (await JSZip.loadAsync(bytes)).file("word/document.xml")?.async("string")) ?? "" };
}

describe("document tables", () => {
  it("sizes columns by their text: the Action column gets the room, Owner and Due hold their text on one line", async () => {
    const { xml } = await documentXml(meetingMinutes);
    const tbl = /<w:tbl>[\s\S]*?<\/w:tbl>/.exec(xml)![0];
    const grid = [...tbl.matchAll(/<w:gridCol w:w="(\d+)"/g)].map((m) => Number(m[1]));
    // A4 less two 1 in margins = 9026 twips, all of it used.
    expect(grid.reduce((a, b) => a + b, 0)).toBe(9026);
    expect(grid[0]!).toBeGreaterThan(grid[1]! + grid[2]!);
    // The widest owner and date fit inside their column after subtracting the cell padding.
    expect(grid[1]! - 280).toBeGreaterThan(textWidth("Lena Novak", 11) * 1440);
    expect(grid[2]! - 280).toBeGreaterThan(textWidth("15 Dec 2026", 11) * 1440);
    expect(tbl).toContain('<w:left w:type="dxa" w:w="140"/>');
    expect(tbl).toContain('<w:sz w:val="22"/>');
    expect(tbl).toContain('<w:tblLayout w:type="fixed"/>');
    // Each cell states its own width (Word reads it before the grid).
    expect(tbl).toContain(`<w:tcW w:type="dxa" w:w="${grid[0]}"/>`);
  });

  it("keeps rows whole, repeats the header, and keeps a short table together with keep-with-next", async () => {
    const { xml } = await documentXml(meetingMinutes);
    const rows = /<w:tbl>[\s\S]*?<\/w:tbl>/.exec(xml)![0].match(/<w:tr>[\s\S]*?<\/w:tr>/g)!;
    expect(rows).toHaveLength(6);
    expect(rows.every((r) => r.includes("<w:cantSplit/>"))).toBe(true);
    expect(rows[0]).toContain("<w:tblHeader/>");
    expect(rows.map((r) => r.includes("<w:keepNext/>"))).toEqual([true, true, true, true, true, false]);
    // A long table may break, but never leaves its header or its last row alone.
    const long = keepWithNextRows(30);
    expect(long.filter(Boolean)).toHaveLength(2);
    expect(long[0] && long[28] && !long[29]).toBe(true);
    expect(documentTableWidths(["A", "B"], [["x", "y"]], 9000).reduce((a, b) => a + b, 0)).toBe(9000);
    // With a caption the last row keeps with it too.
    const captioned = await documentXml({ title: "T", blocks: [{ kind: "table", columns: ["A"], rows: [["x"], ["y"]], caption: "Note" }] });
    expect(captioned.xml.match(/<w:tr>[\s\S]*?<\/w:tr>/g)!.every((r) => r.includes("<w:keepNext/>"))).toBe(true);
  });

  withLibreOffice("never splits a short table across pages in the LibreOffice render", async () => {
    // Tables after filler paragraphs of growing length: some of them meet a page break.
    const blocks: NonNullable<DocumentSpecInput["blocks"]> = [];
    for (let t = 1; t <= 6; t++) {
      blocks.push({ kind: "paragraph", text: Array.from({ length: 4 + t * 3 }, (_, i) => `Filler sentence ${i} of block ${t} to fill the page.`).join(" ") });
      blocks.push({ kind: "table", columns: ["Action", "Owner", "Due"], rows: Array.from({ length: 5 }, (_, r) => [`Task t${t}r${r} to do`, "Tom Price", "1 Dec 2026"]) });
    }
    const { bytes } = await documentXml({ title: "Tables", blocks });
    const { pdf } = await renderToPngs(bytes, "docx", { tools: tools!, dpi: 30 });
    const pages = await pdfWords(pdf, tools!);
    expect(pages.length).toBeGreaterThan(2);
    for (let t = 1; t <= 6; t++) {
      const on = new Set(pages.flatMap((p, i) => (p.words.some((w) => w.text.startsWith(`t${t}r`)) ? [i] : [])));
      expect(on.size, `table ${t} spans pages ${[...on].join(", ")}`).toBe(1);
    }
  });

  it("allows a row taller than the page to split while keeping ordinary rows intact", async () => {
    const { xml } = await documentXml({
      title: "Inspection",
      blocks: [{ kind: "table", columns: ["Entry", "Record"], widths: [15, 85], rows: [
        ["Tall", Array.from({ length: 65 }, (_, i) => `Check ${i + 1}`).join("\n")],
        ["Short", "Verified"],
      ] }],
    });
    const rows = [...xml.matchAll(/<w:tr>[\s\S]*?<\/w:tr>/g)].map((match) => match[0]);
    expect(rows.map((row) => row.includes("<w:cantSplit/>"))).toEqual([true, false, true]);
    expect(rows[0]).not.toContain("<w:keepNext/>");
    expect(rows[1]).toContain("Check 65");
  });

  withLibreOffice("repeats the header and keeps the heading, records and caption attached in the LibreOffice render", async () => {
    const records = Array.from({ length: 38 }, (_, i) => [`Record${i + 1}`, `Start${i + 1}\nReview and sign this inspection record.\nEnd${i + 1}`]);
    const { bytes } = await documentXml({ title: "Inspection", blocks: [
      { kind: "heading", level: 1, text: "Register" },
      { kind: "table", columns: ["Entry", "Details"], rows: records, caption: "Caption marker" },
      { kind: "heading", level: 1, text: "Handover" },
      { kind: "list", style: "number", items: ["File the signed register."] },
    ] });
    const { pdf } = await renderToPngs(bytes, "docx", { tools: tools!, dpi: 30 });
    const pages = (await pdfWords(pdf, tools!)).map((page) => page.words.map((word) => word.text));
    const tablePages = pages.filter((words) => words.some((word) => /^Record\d+$/.test(word)));
    expect(tablePages.length).toBeGreaterThan(1);
    expect(tablePages.every((words) => words.includes("Entry") && words.includes("Details"))).toBe(true);
    expect(pages.find((words) => words.includes("Register"))).toContain("Record1");
    expect(pages.find((words) => words.includes("Caption"))).toContain("Record38");
    expect(pages.find((words) => words.includes("Handover"))).toContain("1.");
    for (const [i, [record]] of records.entries()) {
      const containing = pages.filter((words) => words.includes(record!));
      expect(containing).toHaveLength(1);
      expect(containing[0]).toContain(`Start${i + 1}`);
      expect(containing[0]).toContain(`End${i + 1}`);
    }
  });
});

describe("csv decimals", () => {
  // The open-invoices brief gave 1200.50; the model sent it as a number and the file said 1200.5.
  const rows = [
    ["INV-1", 1200.5, "1200.50", "-1200.50"],
    ["INV-2", 99.95, "+3", "-2+3+cmd"],
    ["INV-3", 830, "=Cobalt GmbH", "4"],
  ];

  it("keeps a number given as text exactly as written, and leaves plain signed numbers unguarded", () => {
    const text = csvText(rows);
    expect(text).toContain(",1200.50,-1200.50\r\n");
    expect(text).toContain(",+3,'-2+3+cmd\r\n");
    expect(text).toContain(",'=Cobalt GmbH,4\r\n");
  });

  it("writes fixed decimals per column, or each column's most decimals", () => {
    expect(csvText(rows, { decimals: [null, 2] }).split("\r\n").map((l) => l.split(",")[1])).toEqual(["1200.50", "99.95", "830.00", undefined]);
    expect(csvText(rows, { decimals: "column" }).split("\r\n")[0]).toBe("INV-1,1200.50,1200.50,-1200.50");
    expect(csvText([[1.5], [2]], { decimals: "column", locale: "de-DE", delimiter: ";" })).toBe("1,5\r\n2,0\r\n");
    // Text cells and the header are never reformatted.
    expect(csvText([["1.5"]], { header: ["2"], decimals: [3] })).toBe("2\r\n1.5\r\n");
    expect(csvText(rows)).toContain("INV-1,1200.5,");
  });
});

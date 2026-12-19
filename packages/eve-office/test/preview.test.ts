import { findOfficeTools } from "@vatsonai/office-render";
import { EXAMPLE_DECK_SPEC, EXAMPLE_DOCUMENT_SPEC, EXAMPLE_WORKBOOK_SPEC } from "@vatsonai/office-spec";
import { afterAll, beforeEach, describe, expect, it } from "vitest";

import extension from "../extension/extension";
import createDeck from "../extension/tools/create_deck";
import createDocument from "../extension/tools/create_document";
import createWorkbook from "../extension/tools/create_workbook";
import type { PreviewToolOutput } from "@vatsonai/office-tools";
import previewFile from "../extension/tools/preview_file";
import { fakeContext, fakeSandbox, hostSandbox, type FakeSandbox } from "./helpers";

type Tool = { execute: (input: never, ctx: never) => Promise<unknown>; toModelOutput: (output: never) => { type: string; value: unknown } };
const call = async (tool: unknown, input: unknown, sandbox: FakeSandbox) => {
  const t = tool as Tool;
  const output = await t.execute(input as never, fakeContext(sandbox));
  return { output, model: t.toModelOutput(output as never) };
};

/** Creates a file with a create tool, then previews it; returns the preview output and model text. */
async function made(tool: unknown, spec: unknown, sandbox: FakeSandbox, preview: { images?: boolean; pages?: string } = {}) {
  const created = await call(tool, { filename: "seeded", spec }, sandbox);
  const out = created.output as { ok: boolean; file?: { path: string } };
  expect(out.ok, JSON.stringify(created.output).slice(0, 400)).toBe(true);
  expect(String(created.model.value)).toContain(`Call preview_file on ${out.file!.path} to check the layout before you deliver.`);
  const p = await call(previewFile, { path: out.file!.path, ...preview }, sandbox);
  return { output: p.output as Extract<PreviewToolOutput, { ok: true }>, model: p.model };
}

const ids = (o: Extract<PreviewToolOutput, { ok: true }>, severity?: string) => o.findings.filter((f) => !severity || f.severity === severity).map((f) => `${f.id}@${f.location}`);
const long = (n: number) => `Revenue in the northern region rose after the new warehouse opened and delivery times fell by one day across all ${n} customer groups`;

let sandbox: FakeSandbox;
beforeEach(() => {
  sandbox = fakeSandbox();
  extension({ recalc: "never" });
});

describe("preview_file level 1 (no LibreOffice, no sandbox commands)", () => {
  it("finds an overflowing bullet list", async () => {
    const spec = { title: "Overflow", slides: [{ kind: "bullets", title: "Too much text", bullets: Array.from({ length: 10 }, (_, i) => long(i)) }] };
    const { output, model } = await made(createDeck, spec, sandbox);
    expect(output.level).toBe(1);
    expect(ids(output, "error")).toContain("text-overflow@slide 1");
    expect(output.findings.find((f) => f.id === "text-overflow")!.fix).toContain("slides[0]");
    expect(String(model.value)).toMatch(/^Preview of \/workspace\/office\/seeded\.pptx: 1 slide \(level 1, measured from the file without a render; no sandbox/);
  });

  it("finds a near-empty slide", async () => {
    const { output } = await made(createDeck, { title: "Sparse", slides: [{ kind: "bullets", title: "Status", bullets: ["On track"] }] }, sandbox);
    expect(ids(output, "warning")).toContain("near-empty@slide 1");
  });

  it("finds a chart with no data and a text clipped by its neighbour cell", async () => {
    // Recalculated (IronCalc), so the formula's text result is in the file; the
    // compiler sizes columns for typed labels, not for formula results.
    extension({});
    const spec = {
      sheets: [
        {
          name: "Plan",
          cells: [
            { ref: "A1", formula: '="Monthly rent of the northern warehouse, "&"EUR per month"' },
            { ref: "B1", value: 1200, role: "input" },
            { ref: "A3", value: "Jan" },
            { ref: "B3", role: "input" },
            { ref: "A4", value: "Feb" },
            { ref: "B4", role: "input" },
          ],
          charts: [{ type: "column", title: "Rent", categories: "Plan!A3:A4", series: [{ name: "Rent", values: "Plan!B3:B4" }], anchor: "D2" }],
        },
      ],
    };
    const { output } = await made(createWorkbook, spec, sandbox);
    expect(ids(output, "error")).toContain('cell-clipped@sheet "Plan"!A1');
    expect(ids(output, "error")).toContain('chart-empty@sheet "Plan", chart "Rent"');
    expect(output.outline[0]).toMatch(/^Sheet "Plan": A1:B4/);
  });

  it("a chart over [[placeholder]] inputs waits for data: info, not an error", async () => {
    extension({});
    const spec = {
      sheets: [
        {
          name: "Plan",
          cells: [
            { ref: "A3", value: "Jan" },
            { ref: "B3", value: "[[Rent, January]]", role: "input" },
            { ref: "A4", value: "Feb" },
            { ref: "B4", value: "[[Rent, February]]", role: "input" },
          ],
          charts: [{ type: "column", title: "Rent", categories: "Plan!A3:A4", series: [{ name: "Rent", values: "Plan!B3:B4" }], anchor: "D2" }],
        },
      ],
    };
    const { output } = await made(createWorkbook, spec, sandbox);
    expect(ids(output, "error")).not.toContain('chart-empty@sheet "Plan", chart "Rent"');
    expect(ids(output, "info")).toContain('chart-waiting@sheet "Plan", chart "Rent"');
  });

  it("finds a lonely last page", async () => {
    const para = (i: number) => ({ kind: "paragraph", text: `${long(i)}. ${long(i + 1)}. ${long(i + 2)}.` });
    // Enough paragraphs to fill page 1 and spill two lines onto page 2.
    let n = 6;
    for (;;) {
      const spec = { title: "Report", blocks: Array.from({ length: n }, (_, i) => para(i)) };
      const { output } = await made(createDocument, spec, sandbox);
      if (output.count === 2) {
        expect(ids(output)).toContain("lonely-last-page@page 2 (estimated)");
        expect(output.outline[0]).toContain("estimated");
        return;
      }
      n++;
      expect(n).toBeLessThan(30);
    }
  });

  it("finds no error or warning in the example specs, and lists placeholders as info", async () => {
    for (const [tool, spec, unit] of [
      [createDeck, EXAMPLE_DECK_SPEC, "Slide 1:"],
      [createWorkbook, EXAMPLE_WORKBOOK_SPEC, 'Sheet "Assumptions":'],
      [createDocument, EXAMPLE_DOCUMENT_SPEC, "Page 1:"],
    ] as const) {
      const { output, model } = await made(tool, spec, sandbox);
      expect(ids(output, "error"), JSON.stringify(output.findings)).toEqual([]);
      expect(ids(output, "warning"), JSON.stringify(output.findings)).toEqual([]);
      expect(output.outline.join("\n")).toContain(unit);
      expect(String(model.value)).toContain("The automated layout checks reported no errors or warnings.");
    }
    const { output } = await made(createDeck, { title: "Plan", slides: [{ kind: "bullets", title: "Results", bullets: ["Revenue [[amount]]", "Costs [[amount]]"] }] }, sandbox);
    expect(output.findings.filter((f) => f.id === "placeholder").map((f) => f.severity)).toEqual(["info"]);
    expect(output.findings.find((f) => f.id === "placeholder")!.message).toContain("[[amount]]");
  });

  it("design checks: a table of amounts without a total, money without a currency, three bullet slides in a row", async () => {
    const table = { kind: "table", title: "Costs by line", columns: ["Cost line", "Budget", "Actual"], rows: [["Rent", 1200, 1300], ["Pay", 800, 750], ["Travel", 300, 420]] };
    const bare = await made(createDeck, { title: "Costs", slides: [{ kind: "title", title: "Q3 costs" }, table] }, sandbox);
    expect(ids(bare.output, "warning")).toEqual(expect.arrayContaining(["table-no-total@slide 2", "money-no-currency@slide 2"]));
    expect(bare.output.findings.find((f) => f.id === "table-no-total")!.fix).toContain('"total": true on slides[1]');
    const fixed = await made(createDeck, { title: "Costs", slides: [{ kind: "title", title: "Q3 costs" }, { ...table, total: true, currency: "EUR" }] }, sandbox);
    expect(ids(fixed.output).filter((x) => /table-no-total|money-no-currency/.test(x))).toEqual([]);

    const bullets = (t: string) => ({ kind: "bullets", title: t, bullets: ["Revenue rose in the north after the warehouse opened", "Delivery times fell by one day", "Two new customers signed in August", "Costs stayed within the plan", "The team grew by two people"] });
    const flat = await made(createDeck, { title: "Review", slides: [{ kind: "title", title: "Review" }, bullets("Sales"), bullets("Operations"), bullets("People")] }, sandbox);
    expect(ids(flat.output, "warning")).toContain("monotone-deck@slides 2-4");
  });

  it("design checks: workbook money cells with no currency anywhere, document table of amounts without a total", async () => {
    const cells = (label: string) => [
      { ref: "A1", value: "Month", role: "header" }, { ref: "B1", value: "Revenue", role: "header" }, { ref: "C1", value: "Costs", role: "header" },
      ...[2, 3, 4].flatMap((r) => [{ ref: `A${r}`, value: `M${r}` }, { ref: `B${r}`, value: 12000 * r, style: { numFmt: "#,##0" } }, { ref: `C${r}`, value: 9000 * r, style: { numFmt: "#,##0" } }]),
      { ref: "A5", value: label, role: "total" }, { ref: "B5", formula: "SUM(B2:B4)", role: "total", style: { numFmt: "#,##0" } }, { ref: "C5", formula: "SUM(C2:C4)", role: "total", style: { numFmt: "#,##0" } },
    ];
    const plain = await made(createWorkbook, { sheets: [{ name: "Plan", cells: cells("Total") }] }, sandbox);
    expect(ids(plain.output, "warning")).toContain('money-no-currency@sheet "Plan"!B2');
    const named = await made(createWorkbook, { sheets: [{ name: "Plan", cells: cells("Total").map((c) => (c.ref === "B1" ? { ...c, value: "Revenue (EUR)" } : c.ref === "C1" ? { ...c, value: "Costs (EUR)" } : c)) }] }, sandbox);
    expect(ids(named.output).filter((x) => x.startsWith("money-no-currency"))).toEqual([]);

    const doc = await made(createDocument, { title: "Budget", blocks: [{ kind: "table", columns: ["Cost line", "Budget"], rows: [["Rent", 1200], ["Pay", 800]] }] }, sandbox);
    expect(ids(doc.output, "warning")).toContain("table-no-total@page 1 (estimated)");
  });

  it("design checks leave alone what is not money or needs no total: stock counts, a units column, a P&L's bottom line", async () => {
    const stock = [
      { ref: "A1", value: "Item", role: "header" }, { ref: "B1", value: "In stock", role: "header" }, { ref: "C1", value: "Reorder at", role: "header" },
      ...["Coffee beans", "Paper cups", "Lids"].flatMap((item, i) => [{ ref: `A${i + 2}`, value: item }, { ref: `B${i + 2}`, value: 900 + i, style: { numFmt: "#,##0" } }, { ref: `C${i + 2}`, value: 1000, style: { numFmt: "#,##0" } }]),
    ];
    const inventory = await made(createWorkbook, { sheets: [{ name: "Stock", cells: stock }] }, sandbox);
    expect(ids(inventory.output).filter((x) => /money-no-currency|table-no-total/.test(x))).toEqual([]);

    const units = await made(
      createWorkbook,
      { sheets: [{ name: "Data", tables: [{ at: "A1", columns: [{ header: "product" }, { header: "units", numFmt: '#,##0 "units"' }, { header: "revenue_eur", numFmt: '#,##0 "EUR"' }], rows: [["a", 1, 10], ["b", 2, 20], ["c", 3, 30]] }] }] },
      sandbox,
    );
    expect(ids(units.output).filter((x) => x.startsWith("money-no-currency"))).toEqual([]);

    const pnl = [
      { ref: "A1", value: "Line (EUR)", role: "header" }, { ref: "B1", value: "2025", role: "header" },
      { ref: "A2", value: "Revenue (EUR)" }, { ref: "B2", value: 1200000, role: "input", style: { numFmt: "#,##0" } },
      { ref: "A3", value: "Operating expenses (EUR)" }, { ref: "B3", value: 380000, role: "input", style: { numFmt: "#,##0" } },
      { ref: "A4", value: "Depreciation (EUR)" }, { ref: "B4", value: 30000, role: "input", style: { numFmt: "#,##0" } },
      { ref: "A5", value: "Net profit (EUR)" }, { ref: "B5", formula: "B2-B3-B4", style: { numFmt: "#,##0" } },
    ];
    const statement = await made(createWorkbook, { sheets: [{ name: "P&L", cells: pnl }] }, sandbox);
    expect(ids(statement.output).filter((x) => x.startsWith("table-no-total"))).toEqual([]);
  });

  it("draws deck slides (level 1.5) within the image limits when images are asked for", async () => {
    const { output, model } = await made(createDeck, EXAMPLE_DECK_SPEC, sandbox, { images: true, pages: "1-10" });
    expect(output.level).toBe(1.5);
    expect(output.images.length).toBeLessThanOrEqual(6);
    expect(output.images.map((i) => i.page)).toEqual([1, 2, 3, 4, 5, 6]);
    expect(output.imageCoverage).toEqual({ unit: "slide", total: 10, basis: "approximate", omitted: 4, nextPages: "7-10" });
    expect(output.images.every((i) => i.width <= 1000)).toBe(true);
    expect(output.images.reduce((a, i) => a + Buffer.from(i.base64, "base64").length, 0)).toBeLessThan(1_500_000);
    expect(Buffer.from(output.images[0]!.base64, "base64").subarray(1, 4).toString()).toBe("PNG");
    expect(model.type).toBe("content");
  });

  it("reports a missing file and a file that is not Office", async () => {
    expect((await call(previewFile, { path: "/workspace/office/none.pptx" }, sandbox)).output).toMatchObject({ ok: false, error: "No file at /workspace/office/none.pptx." });
    await sandbox.writeBinaryFile({ path: "office/x.pptx", content: new TextEncoder().encode("hello") });
    expect((await call(previewFile, { path: "/workspace/office/x.pptx" }, sandbox)).output).toMatchObject({ ok: false });
  });
});

const tools = findOfficeTools();
describe.skipIf(!tools)("preview_file level 2 (LibreOffice in the sandbox)", () => {
  const cleanup: (() => Promise<void>)[] = [];
  afterAll(async () => Promise.all(cleanup.map((c) => c())));

  it("renders in the sandbox, merges findings, and keeps images within the limits", async () => {
    const box = await hostSandbox();
    cleanup.push(box.dispose);
    const spec = { title: "Overflow", slides: [...EXAMPLE_DECK_SPEC.slides.slice(0, 8), { kind: "bullets", title: "Too much text", bullets: Array.from({ length: 10 }, (_, i) => long(i)) }] };
    const { output, model } = await made(createDeck, spec, box, { images: true });
    expect(output.level, output.levelNote).toBe(2);
    expect(ids(output, "error")).toContain("text-overflow@slide 9");
    // Level 2 measures replace the level 1 estimates of the same check.
    expect(output.findings.filter((f) => f.id === "text-overflow" && f.location === "slide 9")).toHaveLength(1);
    expect(output.images.map((i) => i.page)).toEqual([1, 2, 3, 4, 5, 6]);
    expect(output.imageCoverage).toEqual({ unit: "slide", total: 9, basis: "libreoffice", omitted: 3, nextPages: "7-9" });
    const total = output.images.reduce((a, i) => a + Buffer.from(i.base64, "base64").length, 0);
    expect(total).toBeLessThan(1_500_000);
    expect(output.images.every((i) => i.width <= 1000 && i.width >= 300)).toBe(true);
    const summary = (model.value as { type: string; text?: string }[])[0]!.text;
    expect(summary).toContain('pages: "7-9"');
    expect(summary).toContain("ERROR [text-overflow] (render measurement) slide 9");
    const followup = await call(previewFile, { path: output.path, images: true, pages: output.imageCoverage?.nextPages }, box);
    expect(followup.output).toMatchObject({
      images: [{ page: 7 }, { page: 8 }, { page: 9 }],
      imageCoverage: { unit: "slide", total: 9, basis: "libreoffice", omitted: 6 },
    });
    expect((followup.output as typeof output).imageCoverage?.nextPages).toBeUndefined();
    // The temp folder in the sandbox is gone.
    const left = await box.run({ command: 'ls -d "${TMPDIR:-/tmp}"/office-preview-* 2>/dev/null | wc -l' });
    expect(Number(left.stdout.trim())).toBe(0);
  }, 180_000);

  it("does not count chart axis labels as overflow of a title that names the same figures", async () => {
    const box = await hostSandbox();
    cleanup.push(box.dispose);
    const spec = {
      title: "ARR",
      slides: [
        { kind: "stat", title: "ARR reached 3.4 million EUR", stats: [{ value: "3.4M EUR", caption: "ARR now" }, { value: "2.9M EUR", caption: "ARR at end of last year" }] },
        { kind: "chart", title: "ARR grew from 2.9 to 3.4 million EUR", takeaway: "ARR is up 0.5 million EUR since the end of last year.", chart: { type: "column", categories: ["End of last year", "Current"], series: [{ name: "ARR", values: [2.9, 3.4] }], numFmt: "0.0", unit: "EUR million" } },
      ],
    };
    const { output } = await made(createDeck, spec, box);
    expect(output.level).toBe(2);
    expect(ids(output, "error")).toEqual([]);
  }, 120_000);
});

import JSZip from "jszip";
import type { PdfPage } from "../deck-layout";
import { resolveTarget } from "../xml";
import { renderInRunner } from "./rendered";
import type { PreviewFinding, PreviewPrintCoverage, PreviewRunner } from "./types";
import { colName, type WorkbookModel, type WorkbookSheet } from "./workbook";

export const PRINT_PROBE_MAX_CELLS = 40_000;

const MARKER = /^zq([0-9a-z]+)([0-9a-z])$/;
const attr = (tag: string, name: string) => new RegExp(`\\b${name}="([^"]*)"`).exec(tag)?.[1];

export function printMarker(index: number): string {
  return `zq${index.toString(36)}${((index * 7 + 3) % 36).toString(36)}`;
}

export function readPrintMarker(word: string): number | null {
  const m = MARKER.exec(word);
  if (!m) return null;
  const index = Number.parseInt(m[1]!, 36);
  return ((index * 7 + 3) % 36).toString(36) === m[2] ? index : null;
}

const MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

function unprefixed(xml: string): string {
  const prefixes = new Set([...xml.matchAll(/\bxmlns:([\w.-]+)="([^"]*)"/g)].filter((m) => m[2] === MAIN_NS).map((m) => m[1]));
  if (!prefixes.size) return xml;
  return xml
    .replace(/<(\/?)([\w.-]+):(?=[\w.-]+\b)/g, (tag, closing: string, prefix: string) => (prefixes.has(prefix) ? `<${closing}` : tag))
    .replace(/\bxmlns:([\w.-]+)="([^"]*)"/g, (decl, prefix: string) => (prefixes.has(prefix) ? `xmlns="${MAIN_NS}"` : decl));
}

export interface PrintProbe {
  bytes: Uint8Array;
  cells: { sheet: number; row: number; col: number }[];
}

export interface PrintPage {
  page: number;
  sheet: number;
  rows: Set<number>;
  cols: Set<number>;
}

function chartCells(anchor: { c0: number; r0: number; c1: number; r1: number }) {
  const last = (v: number) => (Number.isInteger(v) ? v : Math.floor(v) + 1);
  return { c0: Math.floor(anchor.c0) + 1, c1: Math.max(Math.floor(anchor.c0) + 1, last(anchor.c1)), r0: Math.floor(anchor.r0) + 1, r1: Math.max(Math.floor(anchor.r0) + 1, last(anchor.r1)) };
}

function extent(sheet: WorkbookSheet) {
  let rows = 0;
  let cols = 0;
  for (const c of sheet.cells) (rows = Math.max(rows, c.row)), (cols = Math.max(cols, c.col));
  for (const m of sheet.merges) (rows = Math.max(rows, m.r1)), (cols = Math.max(cols, m.c1));
  for (const chart of sheet.charts) {
    if (!chart.anchor) continue;
    const a = chartCells(chart.anchor);
    rows = Math.max(rows, a.r1);
    cols = Math.max(cols, a.c1);
  }
  return { rows, cols };
}

export async function buildPrintProbe(bytes: Uint8Array, model: WorkbookModel): Promise<PrintProbe | null> {
  const zip = await JSZip.loadAsync(bytes);
  const book = unprefixed((await zip.file("xl/workbook.xml")?.async("string")) ?? "");
  const relsXml = (await zip.file("xl/_rels/workbook.xml.rels")?.async("string")) ?? "";
  const targets = new Map<string, string>();
  for (const m of relsXml.matchAll(/<Relationship\b[^>]*>/g)) {
    const id = attr(m[0], "Id");
    const target = attr(m[0], "Target");
    if (id && target) targets.set(id, resolveTarget("xl/workbook.xml", target));
  }
  const parts = [...book.matchAll(/<sheet\b[^>]*>/g)].map((m) => targets.get(attr(m[0], "r:id") ?? "")).filter((p): p is string => Boolean(p));
  if (parts.length !== model.sheets.length) return null;
  const sizes = model.sheets.map((s) => (s.hidden ? { rows: 0, cols: 0 } : extent(s)));
  if (sizes.reduce((n, s) => n + s.rows * s.cols, 0) > PRINT_PROBE_MAX_CELLS) return null;
  const cells: PrintProbe["cells"] = [];
  for (const [i, sheet] of model.sheets.entries()) {
    const part = parts[i]!;
    const { rows, cols } = sizes[i]!;
    if (sheet.hidden || !rows || !cols) continue;
    const xml = unprefixed((await zip.file(part)?.async("string")) ?? "");
    const colStyle = new Map<number, string>();
    for (const c of xml.matchAll(/<col\b[^>]*>/g)) {
      const style = attr(c[0], "style");
      if (!style) continue;
      for (let k = Number(attr(c[0], "min")); k <= Number(attr(c[0], "max")) && k <= cols; k++) colStyle.set(k, style);
    }
    const rowTags = new Map<number, string>();
    const kept = new Map<string, { style?: string; wrap: boolean }>();
    for (const r of xml.matchAll(/<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g)) {
      const n = Number(attr(r[1]!, "r"));
      rowTags.set(n, r[1]!.replace(/\s*\bspans="[^"]*"/, ""));
      for (const c of (r[2] ?? "").matchAll(/<c\b([^>]*?)(?:\/>|>[\s\S]*?<\/c>)/g)) {
        const style = attr(c[1]!, "s");
        kept.set(attr(c[1]!, "r") ?? "", { ...(style ? { style } : {}), wrap: Boolean(model.formats[Number(style ?? 0)]?.wrap) });
      }
    }
    const covered = (r: number, c: number) => sheet.merges.some((m) => r >= m.r0 && r <= m.r1 && c >= m.c0 && c <= m.c1 && (r !== m.r0 || c !== m.c0));
    const text = new Map(sheet.cells.map((c) => [c.ref, c.text]));
    const out: string[] = [];
    for (let r = 1; r <= rows; r++) {
      const row: string[] = [];
      for (let c = 1; c <= cols; c++) {
        if (covered(r, c)) continue;
        const ref = `${colName(c)}${r}`;
        const cell = kept.get(ref);
        const style = cell?.style ?? colStyle.get(c);
        const s = style ? ` s="${style}"` : "";
        if (cell?.wrap) {
          const value = (text.get(ref) ?? "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
          row.push(`<c r="${ref}"${s} t="inlineStr"><is><t xml:space="preserve">${value}</t></is></c>`);
          continue;
        }
        row.push(`<c r="${ref}"${s} t="inlineStr"><is><t>${printMarker(cells.length)}</t></is></c>`);
        cells.push({ sheet: i, row: r, col: c });
      }
      out.push(`<row${rowTags.get(r) ?? ` r="${r}"`}>${row.join("")}</row>`);
    }
    const body = `<sheetData>${out.join("")}</sheetData>`;
    zip.file(part, xml.replace(/<sheetData\b[^>]*\/>|<sheetData\b[^>]*>[\s\S]*?<\/sheetData>/, () => body).replace(/<drawing\b[^>]*\/>/g, ""));
  }
  if (zip.file("xl/calcChain.xml")) {
    zip.remove("xl/calcChain.xml");
    zip.file("xl/_rels/workbook.xml.rels", relsXml.replace(/<Relationship\b[^>]*calcChain[^>]*\/>/g, ""));
    const types = (await zip.file("[Content_Types].xml")?.async("string")) ?? "";
    zip.file("[Content_Types].xml", types.replace(/<Override\b[^>]*calcChain[^>]*\/>/g, ""));
  }
  return { bytes: await zip.generateAsync({ type: "uint8array", compression: "DEFLATE" }), cells };
}

export function printPages(pages: readonly PdfPage[], probe: PrintProbe): (PrintPage | null)[] {
  return pages.map((page, i) => {
    const found = page.words.map((w) => readPrintMarker(w.text)).filter((n): n is number => n !== null && n < probe.cells.length).map((n) => probe.cells[n]!);
    if (!found.length) return null;
    const count = new Map<number, number>();
    for (const f of found) count.set(f.sheet, (count.get(f.sheet) ?? 0) + 1);
    const sheet = [...count].sort((a, b) => b[1] - a[1] || a[0] - b[0])[0]![0];
    const mine = found.filter((f) => f.sheet === sheet);
    return { page: i + 1, sheet, rows: new Set(mine.map((f) => f.row)), cols: new Set(mine.map((f) => f.col)) };
  });
}

const span = (p: PrintPage) => {
  const cols = [...p.cols];
  const rows = [...p.rows];
  return `${colName(Math.min(...cols))}${Math.min(...rows)}:${colName(Math.max(...cols))}${Math.max(...rows)}`;
};

const pageList = (pages: number[]) => (pages.length === 1 ? `page ${pages[0]}` : `pages ${pages.slice(0, -1).join(", ")} and ${pages.at(-1)}`);

export function printFindings(model: WorkbookModel, pages: readonly (PrintPage | null)[]): { findings: PreviewFinding[]; coverage: PreviewPrintCoverage[] } {
  const findings: PreviewFinding[] = [];
  const add = (id: string, location: string, message: string, fix: string) => findings.push({ id, severity: "warning", location, message, fix, level: 2 });
  const coverage: PreviewPrintCoverage[] = [];
  for (const [i, sheet] of model.sheets.entries()) {
    if (sheet.hidden) continue;
    const mine = pages.filter((p): p is PrintPage => p?.sheet === i);
    coverage.push({ sheet: sheet.name, pages: mine.map((p) => ({ page: p.page, range: span(p) })) });
    if (mine.length < 2) continue;
    const cols = new Set(mine.flatMap((p) => [...p.cols]));
    const rows = new Set(mine.flatMap((p) => [...p.rows]));
    if (!mine.some((p) => cols.size === p.cols.size)) {
      const wide = mine.map((p) => `page ${p.page} ${span(p)}`).join(", ");
      add("print-columns-split", `sheet "${sheet.name}"`, `In the print, the sheet's columns do not fit one page width: ${wide}.`, "Set print: { fitWidth: true } on the sheet in the spec (with landscape: true for a wide sheet), or narrow the columns.");
    }
    for (const chart of sheet.charts) {
      if (!chart.anchor) continue;
      const a = chartCells(chart.anchor);
      const chartCols = [...cols].filter((c) => c >= a.c0 && c <= a.c1);
      const chartRows = [...rows].filter((r) => r >= a.r0 && r <= a.r1);
      if (!chartCols.length || !chartRows.length) continue;
      if (mine.some((p) => chartCols.every((c) => p.cols.has(c)) && chartRows.every((r) => p.rows.has(r)))) continue;
      const on = mine.filter((p) => chartCols.some((c) => p.cols.has(c)) && chartRows.some((r) => p.rows.has(r))).map((p) => p.page);
      add("chart-split", `sheet "${sheet.name}", chart${chart.title ? ` "${chart.title}"` : ""}`, `In the print, the chart is cut across ${pageList(on)}.`, "Fit the sheet to one page width with print: { fitWidth: true }, or place the chart where one page holds it whole.");
    }
  }
  return { findings, coverage };
}

export function printOutline(outline: readonly string[], model: WorkbookModel, coverage: readonly PreviewPrintCoverage[]): string[] {
  const by = new Map(coverage.map((c) => [c.sheet, c]));
  return outline.map((line, i) => {
    const sheet = model.sheets[i];
    const c = sheet && !sheet.hidden ? by.get(sheet.name) : undefined;
    if (!c) return line;
    if (!c.pages.length) return `${line}; prints on no page`;
    return `${line}; prints on ${c.pages.map((p) => `page ${p.page} (${p.range})`).join(", ")}`;
  });
}

export async function measurePrint(
  bytes: Uint8Array,
  model: WorkbookModel,
  runner: PreviewRunner,
  pageCount: number,
  timeoutMs: number,
): Promise<{ findings: PreviewFinding[]; coverage: PreviewPrintCoverage[] } | string> {
  const probe = await buildPrintProbe(bytes, model).catch(() => null);
  if (!probe) return "print coverage not measured (sheets too large or unreadable)";
  const rendered = await renderInRunner(probe.bytes, "xlsx", runner, { timeoutMs, imagePages: [], imageWidth: 300, maxImageBytes: 0 });
  if (typeof rendered === "string") return `print coverage not measured (${rendered})`;
  if (rendered.pages.length !== pageCount) return `print coverage not measured (the probe printed ${rendered.pages.length} pages for ${pageCount})`;
  return printFindings(model, printPages(rendered.pages, probe));
}

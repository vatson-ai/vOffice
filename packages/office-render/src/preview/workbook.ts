import JSZip from "jszip";
import { scanWorkbook } from "../formula-errors";
import { BOLD_WIDTH, textWidth } from "../text-measure";
import { decodeXml, resolveTarget } from "../xml";
import { fontFindings, placeholderFindings, type PreviewDraft } from "./common";
import { parseChart, type DeckChart } from "./deck";
import type { PreviewFinding } from "./types";
import { workbookDesignFindings } from "./design";

// Level 1 for workbooks: sheets, cells, styles, tables and charts read back
// from the .xlsx. Column widths are compared with the text measured the way
// the workbook compiler sizes label columns (Arial-class glyph widths over the
// default font's digit width, plus one unit of padding).

const attr = (tag: string, name: string) => new RegExp(`\\b${name}="([^"]*)"`).exec(tag)?.[1];

async function sheetXml(zip: JSZip, part: string): Promise<string> {
  const xml = (await zip.file(part)?.async("string")) ?? "";
  const prefixes = new Set([...xml.matchAll(/\bxmlns:([\w.-]+)="http:\/\/schemas\.openxmlformats\.org\/spreadsheetml\/2006\/main"/g)].map((m) => m[1]));
  if (!prefixes.size) return xml;
  return xml.replace(/<(\/?)([\w.-]+):(?=[\w.-]+\b)/g, (tag, closing: string, prefix: string) => prefixes.has(prefix) ? `<${closing}` : tag);
}

export interface WorkbookCell {
  ref: string;
  row: number;
  col: number;
  /** Shown text for text cells; the cached value as text for others. */
  text: string;
  kind: "text" | "number" | "bool" | "error" | "empty";
  formula?: string;
  cached: boolean;
  style: number;
}

export interface CellFormat {
  sizePt: number;
  bold: boolean;
  wrap: boolean;
  numFmt: string;
  font: string;
  italic?: boolean;
  color?: string;
  fill?: string;
  align?: string;
  valign?: string;
  indent?: number;
  /** Border sides with a line: l, r, t, b; and a double bottom. */
  border?: { l?: boolean; r?: boolean; t?: boolean; b?: boolean; bDouble?: boolean; bThick?: boolean };
}

export interface WorkbookSheet {
  name: string;
  hidden: boolean;
  cells: WorkbookCell[];
  /** 1-based column -> width in character units. */
  widths: Map<number, number>;
  defaultWidth: number;
  merges: { r0: number; c0: number; r1: number; c1: number }[];
  tables: { name: string; ref: string; columns: number }[];
  charts: (DeckChart & { valueBindings: ChartValueBinding[]; anchor?: { c0: number; r0: number; c1: number; r1: number } })[];
  freeze?: string;
  /** 1-based row -> height in points, where the sheet sets one. */
  heights?: Map<number, number>;
  defaultHeightPt?: number;
  gridlines?: boolean;
  fitToPage: boolean;
  landscape: boolean;
}

interface ChartValueBinding {
  ref: string;
  series: number;
  points: Map<number, number>;
}

function chartValueBindings(xml: string): ChartValueBinding[] {
  return [...xml.matchAll(/<c:ser\b[^>]*>([\s\S]*?)<\/c:ser>/g)].flatMap((series, i) => {
    const values = /<c:(val|yVal)\b[^>]*>([\s\S]*?)<\/c:\1>/.exec(series[1]!)?.[2];
    const numericRef = /<c:numRef\b[^>]*>([\s\S]*?)<\/c:numRef>/.exec(values ?? "")?.[1];
    const ref = /<c:f>([^<]+)<\/c:f>/.exec(numericRef ?? "")?.[1];
    if (!ref) return [];
    const cache = /<c:numCache\b[^>]*>([\s\S]*?)<\/c:numCache>/.exec(numericRef ?? "")?.[1];
    const points = new Map<number, number>();
    for (const point of (cache ?? "").matchAll(/<c:pt\b[^>]*\bidx="(\d+)"[^>]*>\s*<c:v>([^<]*)<\/c:v>/g)) {
      const value = Number(point[2]);
      if (point[2]?.trim() && Number.isFinite(value)) points.set(Number(point[1]), value);
    }
    return [{ ref: decodeXml(ref), series: i + 1, points }];
  });
}

export interface WorkbookModel {
  sheets: WorkbookSheet[];
  formats: CellFormat[];
  basePt: number;
  fonts: Set<string>;
}

export function colOf(ref: string): number {
  let n = 0;
  for (const ch of /^\$?([A-Z]+)/.exec(ref)?.[1] ?? "") n = n * 26 + ch.charCodeAt(0) - 64;
  return n;
}
export const rowOf = (ref: string) => Number(/(\d+)$/.exec(ref.replace(/\$/g, ""))?.[1] ?? 0);
export function colName(c: number): string {
  let s = "";
  for (let n = c; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
}

async function relsOf(zip: JSZip, part: string): Promise<Map<string, string>> {
  const slash = part.lastIndexOf("/");
  const rels = await zip.file(`${part.slice(0, slash)}/_rels/${part.slice(slash + 1)}.rels`)?.async("string");
  const out = new Map<string, string>();
  for (const m of rels?.matchAll(/<Relationship\b[^>]*>/g) ?? []) {
    const id = attr(m[0], "Id");
    const target = attr(m[0], "Target");
    if (id && target && !/TargetMode="External"/.test(m[0])) out.set(id, resolveTarget(part, target));
  }
  return out;
}

const BUILTIN_FORMATS: Record<number, string> = { 0: "General", 1: "0", 2: "0.00", 3: "#,##0", 4: "#,##0.00", 9: "0%", 10: "0.00%", 14: "yyyy-mm-dd" };

async function formatsOf(zip: JSZip, fonts: Set<string>): Promise<{ formats: CellFormat[]; basePt: number }> {
  const xml = await sheetXml(zip, "xl/styles.xml");
  const numFmts = new Map<number, string>(Object.entries(BUILTIN_FORMATS).map(([k, v]) => [Number(k), v]));
  for (const m of xml.matchAll(/<numFmt\b[^>]*>/g)) numFmts.set(Number(attr(m[0], "numFmtId")), decodeXml(attr(m[0], "formatCode") ?? ""));
  const fontList = [...(/<fonts\b[^>]*>([\s\S]*?)<\/fonts>/.exec(xml)?.[1] ?? "").matchAll(/<font\b[^>]*?(?:\/>|>([\s\S]*?)<\/font>)/g)].map((m) => {
    const body = m[1] ?? "";
    const name = attr(/<name\b[^>]*>/.exec(body)?.[0] ?? "", "val") ?? "Calibri";
    fonts.add(decodeXml(name));
    const color = attr(/<color\b[^>]*>/.exec(body)?.[0] ?? "", "rgb");
    return {
      sizePt: Number(attr(/<sz\b[^>]*>/.exec(body)?.[0] ?? "", "val") ?? 11),
      bold: /<b\/>|<b val="(1|true)"\/>/.test(body),
      font: decodeXml(name),
      ...(/<i\/>|<i val="(1|true)"\/>/.test(body) ? { italic: true } : {}),
      ...(color ? { color: color.slice(-6) } : {}),
    };
  });
  const fills = [...(/<fills\b[^>]*>([\s\S]*?)<\/fills>/.exec(xml)?.[1] ?? "").matchAll(/<fill>([\s\S]*?)<\/fill>|<fill\/>/g)].map((m) =>
    /patternType="solid"/.test(m[1] ?? "") ? attr(/<fgColor\b[^>]*>/.exec(m[1]!)?.[0] ?? "", "rgb")?.slice(-6) : undefined,
  );
  const borders = [...(/<borders\b[^>]*>([\s\S]*?)<\/borders>/.exec(xml)?.[1] ?? "").matchAll(/<border\b[^>]*?(?:\/>|>([\s\S]*?)<\/border>)/g)].map((m) => {
    const body = m[1] ?? "";
    const side = (n: string) => attr(new RegExp(`<${n}\\b[^>]*>`).exec(body)?.[0] ?? "", "style");
    const b = side("bottom");
    return { l: Boolean(side("left")), r: Boolean(side("right")), t: Boolean(side("top")), b: Boolean(b), bDouble: b === "double", bThick: b === "medium" || b === "thick" };
  });
  const xfs = /<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(xml)?.[1] ?? "";
  const formats = [...xfs.matchAll(/<xf\b([^>]*?)(?:\/>|>([\s\S]*?)<\/xf>)/g)].map((m) => {
    const font = fontList[Number(attr(m[1]!, "fontId") ?? 0)] ?? { sizePt: 11, bold: false, font: "Calibri" };
    const al = /<alignment\b[^>]*>/.exec(m[2] ?? "")?.[0] ?? "";
    const fill = fills[Number(attr(m[1]!, "fillId") ?? 0)];
    const border = borders[Number(attr(m[1]!, "borderId") ?? 0)];
    return {
      ...font,
      wrap: /wrapText="(1|true)"/.test(m[2] ?? ""),
      numFmt: numFmts.get(Number(attr(m[1]!, "numFmtId") ?? 0)) ?? "General",
      ...(fill ? { fill } : {}),
      ...(border && (border.l || border.r || border.t || border.b) ? { border } : {}),
      ...(attr(al, "horizontal") ? { align: attr(al, "horizontal") } : {}),
      ...(attr(al, "vertical") ? { valign: attr(al, "vertical") } : {}),
      ...(attr(al, "indent") ? { indent: Number(attr(al, "indent")) } : {}),
    };
  });
  return { formats, basePt: fontList[0]?.sizePt ?? 11 };
}

/** Reads the sheets of an .xlsx: cells with their cached values, widths, merges, tables and charts. */
export async function parseWorkbook(bytes: Uint8Array): Promise<WorkbookModel> {
  const zip = await JSZip.loadAsync(bytes, { checkCRC32: true });
  const fonts = new Set<string>();
  const { formats, basePt } = await formatsOf(zip, fonts);
  const sst = await sheetXml(zip, "xl/sharedStrings.xml");
  const runs = (x: string) => [...x.replace(/<rPh\b[\s\S]*?<\/rPh>/g, "").matchAll(/<t(?:\s[^>]*)?>([^<]*)<\/t>/g)].map((m) => decodeXml(m[1]!)).join("");
  const shared = [...sst.matchAll(/<si>([\s\S]*?)<\/si>/g)].map((m) => runs(m[1]!));
  const book = await sheetXml(zip, "xl/workbook.xml");
  const rels = await relsOf(zip, "xl/workbook.xml");
  const sheets: WorkbookSheet[] = [];
  for (const m of book.matchAll(/<sheet\b[^>]*>/g)) {
    const part = rels.get(attr(m[0], "r:id") ?? "");
    if (!part) continue;
    const xml = await sheetXml(zip, part);
    const widths = new Map<number, number>();
    for (const c of xml.matchAll(/<col\b[^>]*>/g)) {
      const hidden = /hidden="(1|true)"/.test(c[0]);
      for (let i = Number(attr(c[0], "min")); i <= Number(attr(c[0], "max")) && i < 16_385; i++) widths.set(i, hidden ? 0 : Number(attr(c[0], "width") ?? 8.43));
    }
    const fmt = /<sheetFormatPr\b[^>]*>/.exec(xml)?.[0] ?? "";
    const cells: WorkbookCell[] = [];
    for (const c of xml.matchAll(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
      const ref = attr(c[1]!, "r") ?? "";
      const type = attr(c[1]!, "t");
      const body = c[2] ?? "";
      const f = /<f\b[^>]*?(?:\/>|>([\s\S]*?)<\/f>)/.exec(body);
      const v = /<v>([\s\S]*?)<\/v>/.exec(body)?.[1];
      let text = "";
      let kind: WorkbookCell["kind"] = "empty";
      if (type === "s") (text = shared[Number(v ?? -1)] ?? ""), (kind = "text");
      else if (type === "inlineStr") (text = runs(/<is>([\s\S]*?)<\/is>/.exec(body)?.[1] ?? "")), (kind = "text");
      else if (type === "str") (text = decodeXml(v ?? "")), (kind = "text");
      else if (type === "e") (text = decodeXml(v ?? "#?")), (kind = "error");
      else if (type === "b") (text = v === "1" ? "TRUE" : "FALSE"), (kind = "bool");
      else if (v !== undefined) (text = v), (kind = "number");
      if (kind === "empty" && !f) continue;
      cells.push({ ref, row: rowOf(ref), col: colOf(ref), text, kind, ...(f ? { formula: decodeXml(f[1] ?? "") } : {}), cached: v !== undefined, style: Number(attr(c[1]!, "s") ?? 0) });
    }
    const merges = [...xml.matchAll(/<mergeCell ref="([A-Z]+\d+):([A-Z]+\d+)"/g)].map((x) => ({ r0: rowOf(x[1]!), c0: colOf(x[1]!), r1: rowOf(x[2]!), c1: colOf(x[2]!) }));
    const sheetRels = await relsOf(zip, part);
    const tables: WorkbookSheet["tables"] = [];
    for (const t of xml.matchAll(/<tablePart r:id="([^"]+)"/g)) {
      const tx = await sheetXml(zip, sheetRels.get(t[1]!) ?? "");
      const tag = /<table\b[^>]*>/.exec(tx)?.[0] ?? "";
      tables.push({ name: decodeXml(attr(tag, "displayName") ?? attr(tag, "name") ?? ""), ref: attr(tag, "ref") ?? "", columns: Number(attr(/<tableColumns\b[^>]*>/.exec(tx)?.[0] ?? "", "count") ?? 0) });
    }
    const charts: WorkbookSheet["charts"] = [];
    for (const d of xml.matchAll(/<drawing r:id="([^"]+)"/g)) {
      const drawingPart = sheetRels.get(d[1]!);
      if (!drawingPart) continue;
      const drawingRels = await relsOf(zip, drawingPart);
      const dx = (await zip.file(drawingPart)?.async("string")) ?? "";
      for (const anchor of dx.matchAll(/<xdr:(?:twoCellAnchor|oneCellAnchor)\b[\s\S]*?<\/xdr:(?:twoCellAnchor|oneCellAnchor)>/g)) {
        const c = /<c:chart\b[^>]*r:id="([^"]+)"/.exec(anchor[0]);
        if (!c) continue;
        const cx = (await zip.file(drawingRels.get(c[1]!) ?? "")?.async("string")) ?? "";
        const pos = (tag: string) => {
          const b = new RegExp(`<xdr:${tag}>([\\s\\S]*?)</xdr:${tag}>`).exec(anchor[0])?.[1] ?? "";
          const n = (k: string) => Number(new RegExp(`<xdr:${k}>(\\d+)</xdr:${k}>`).exec(b)?.[1] ?? 0);
          return { col: n("col") + n("colOff") / 9525 / 64, row: n("row") + n("rowOff") / 9525 / 20 };
        };
        const from = pos("from");
        const to = /<xdr:to>/.test(anchor[0]) ? pos("to") : { col: from.col + 8, row: from.row + 15 };
        charts.push({ ...parseChart(cx), valueBindings: chartValueBindings(cx), anchor: { c0: from.col, r0: from.row, c1: to.col, r1: to.row } });
      }
    }
    const heights = new Map<number, number>();
    for (const r of xml.matchAll(/<row\b[^>]*>/g)) {
      const ht = attr(r[0], "ht");
      if (ht && /customHeight="(1|true)"/.test(r[0])) heights.set(Number(attr(r[0], "r")), Number(ht));
    }
    const pane = /<pane\b[^>]*>/.exec(xml)?.[0];
    const state = attr(m[0], "state");
    sheets.push({
      name: decodeXml(attr(m[0], "name") ?? ""),
      hidden: state === "hidden" || state === "veryHidden",
      cells,
      widths,
      defaultWidth: Number(attr(fmt, "defaultColWidth") ?? 8.43),
      merges,
      tables,
      charts,
      ...(pane && attr(pane, "state") === "frozen" ? { freeze: attr(pane, "topLeftCell") ?? "" } : {}),
      fitToPage: /<pageSetUpPr\b[^>]*fitToPage="(1|true)"/.test(xml),
      heights,
      defaultHeightPt: Number(attr(fmt, "defaultRowHeight") ?? 15),
      gridlines: !/<sheetView\b[^>]*showGridLines="(0|false)"/.test(xml),
      landscape: /<pageSetup\b[^>]*orientation="landscape"/.test(xml),
    });
  }
  return { sheets, formats, basePt, fonts };
}

const loc = (sheet: string, ref: string) => `sheet "${sheet}"!${ref}`;

/** Character units a text needs in a column: the workbook compiler's label measure. */
export function textUnits(text: string, sizePt: number, bold: boolean, basePt: number): number {
  return (textWidth(text, sizePt) * 72 * (bold ? BOLD_WIDTH : 1)) / (0.556 * basePt) + 1;
}

/** Characters a number takes in its format (a rough display width). */
export function numberChars(value: number, numFmt: string): number {
  const section = numFmt.split(";")[0] ?? "";
  if (/[dmyhs]/i.test(section.replace(/"[^"]*"/g, ""))) return 10;
  const digits = Math.trunc(Math.abs(value)).toString().length;
  const grouped = /#,##0|,0/.test(section) ? digits + Math.floor((digits - 1) / 3) : digits;
  const decimals = /\.(0+)/.exec(section)?.[1]?.length ?? (section === "General" ? Math.min(9, (String(value).split(".")[1] ?? "").length) : 0);
  const literal = [...section.matchAll(/"([^"]*)"/g)].reduce((a, m) => a + m[1]!.length, 0) + (/[€$£¥]/.exec(section.replace(/"[^"]*"/g, "")) ? 1 : 0);
  return grouped + (decimals ? decimals + 1 : 0) + (section.includes("%") ? 1 : 0) + literal + (value < 0 ? 2 : 0) + 1;
}

function chartSource(model: WorkbookModel, ref: string) {
  if (ref.startsWith("#REF!") || ref.endsWith("!#REF!")) return "broken" as const;
  const m = /^(?:'((?:[^']|'')+)'|([^!]+))!\$?([A-Z]{1,3})\$?([1-9]\d{0,6})(?::\$?([A-Z]{1,3})\$?([1-9]\d{0,6}))?$/i.exec(ref);
  if (!m) return undefined;
  const name = (m[1]?.replace(/''/g, "'") ?? m[2]!).toLowerCase();
  if (/[\[\]:]/.test(name)) return undefined;
  const sheet = model.sheets.find((s) => s.name.toLowerCase() === name);
  if (!sheet) return "broken" as const;
  const [c0, r0] = [colOf(m[3]!.toUpperCase()), Number(m[4])];
  const [c1, r1] = m[5] ? [colOf(m[5].toUpperCase()), Number(m[6])] : [c0, r0];
  if (c1 < c0 || r1 < r0 || c1 > 16_384 || r1 > 1_048_576 || (c0 !== c1 && r0 !== r1)) return undefined;
  const cells = sheet.cells.filter((c) => c.col >= c0 && c.col <= c1 && c.row >= r0 && c.row <= r1);
  return { cells, pointIndex: (cell: WorkbookCell) => cell.row - r0 + cell.col - c0 };
}

/** The level 1 findings of a workbook. */
export async function checkWorkbook(model: WorkbookModel, bytes: Uint8Array): Promise<PreviewFinding[]> {
  const out: PreviewFinding[] = [];
  const add = (id: string, severity: PreviewFinding["severity"], location: string, message: string, fix: string) => out.push({ id, severity, location, message, fix, level: 1 });
  const scan = await scanWorkbook(bytes);
  for (const e of scan.errors) {
    add("formula-error", "error", loc(e.sheet, e.ref), `The formula ${e.formula ? `=${e.formula} ` : ""}gives ${e.error}.`, e.error === "#DIV/0!" ? "Guard the division in the spec's formula, e.g. =IF(B3=0,0,B4/B3)." : "Fix the reference or name in the spec's formula for this cell.");
  }
  const uncached = scan.formulaCount - scan.cachedCount;
  const hasPlaceholders = model.sheets.some((s) => s.cells.some((c) => c.kind === "text" && /\[\[[^\]]+\]\]/.test(c.text)));
  if (uncached > 0) add("uncached-formulas", "info", "file", `${uncached} of ${scan.formulaCount} formulas have no stored result; Excel computes them on open, and charts on them show no data until then.`, "No action needed; the values here cannot be checked.");
  for (const sheet of model.sheets) {
    if (sheet.hidden) continue;
    if (!sheet.cells.length && !sheet.charts.length) add("near-empty", "warning", `sheet "${sheet.name}"`, "The sheet is empty.", `Remove the sheet "${sheet.name}" from the spec or give it content.`);
    const byPos = new Map(sheet.cells.map((c) => [`${c.row}:${c.col}`, c]));
    const merged = (c: WorkbookCell) => sheet.merges.find((m) => c.row >= m.r0 && c.row <= m.r1 && c.col >= m.c0 && c.col <= m.c1);
    const width = (col: number) => sheet.widths.get(col) ?? sheet.defaultWidth;
    for (const c of sheet.cells) {
      const f = model.formats[c.style] ?? { sizePt: model.basePt, bold: false, wrap: false, numFmt: "General", font: "" };
      const m = merged(c);
      if (m && (m.r0 !== c.row || m.c0 !== c.col)) continue;
      const lastCol = m ? m.c1 : c.col;
      let room = 0;
      for (let k = c.col; k <= lastCol; k++) room += width(k);
      if (c.kind === "text" && !f.wrap && c.text.trim()) {
        const need = Math.max(...c.text.split("\n").map((line) => textUnits(line, f.sizePt, f.bold, model.basePt)));
        const next = byPos.get(`${c.row}:${lastCol + 1}`);
        if (need > room * 1.05 + 0.5 && next && (next.kind !== "empty" || next.formula)) {
          add("cell-clipped", "error", loc(sheet.name, c.ref), `"${c.text.slice(0, 40)}" needs about ${Math.ceil(need)} character widths; the column has ${Math.round(room * 10) / 10}, and ${next.ref} cuts it off.`, `Set a wider column for ${colName(c.col)} in the spec, wrap the cell, or shorten the text.`);
        }
      }
      if (c.kind === "number" && c.cached) {
        const chars = numberChars(Number(c.text), f.numFmt) * (f.sizePt / model.basePt) * (f.bold ? BOLD_WIDTH : 1);
        if (chars > room + 0.5) add("number-hash", "warning", loc(sheet.name, c.ref), `The number ${c.text} needs about ${Math.ceil(chars)} character widths in its format; the column has ${Math.round(room * 10) / 10}, so it may show as ###.`, `Set a wider column for ${colName(c.col)} in the spec.`);
      }
    }
    for (const chart of sheet.charts) {
      const values = chart.series.flatMap((s) => s.values).filter((v): v is number => v !== null);
      // A chart over [[placeholder]] inputs waits for the person's figures: right as it is.
      const waiting = () =>
        add("chart-waiting", "info", where, "The chart waits for data: the workbook's inputs are still [[placeholders]], and the chart fills in once they are entered.", "No action needed; keep the placeholders and the chart.");
      const where = `sheet "${sheet.name}", chart${chart.title ? ` "${chart.title}"` : ""}`;
      if (!chart.series.length) {
        add("chart-empty", "error", where, "The chart has no series.", "Give the chart a series that reads a range of numbers in the spec.");
        continue;
      }
      let checked = 0;
      let pending = false;
      let different = false;
      let numeric = false;
      let nonzero = false;
      for (const binding of chart.valueBindings) {
        const source = chartSource(model, binding.ref);
        if (source === "broken") {
          add("chart-binding-broken", "error", where, `Series ${binding.series} refers to a missing worksheet or cell range (${binding.ref}).`, "Point the chart series at an existing worksheet range.");
          continue;
        }
        if (!source) continue;
        checked++;
        let missing = 0;
        let stale = 0;
        let sourceNonzero = false;
        let first = "";
        for (const cell of source.cells) {
          if (cell.formula !== undefined && !cell.cached) pending = true;
          if (cell.kind !== "number" || !cell.text.trim()) continue;
          const value = Number(cell.text);
          if (!Number.isFinite(value)) continue;
          numeric = true;
          nonzero ||= value !== 0;
          sourceNonzero ||= value !== 0;
          const point = binding.points.get(source.pointIndex(cell));
          if (point === undefined) missing++;
          else if (Math.abs(value - point) > 8 * Number.EPSILON * Math.max(Math.abs(value), Math.abs(point))) stale++;
          else continue;
          first ||= `${cell.ref} has ${cell.text}, chart cache ${point === undefined ? "has no point" : `has ${point}`}`;
        }
        if ((!missing && !stale) || (!binding.points.size && !sourceNonzero)) continue;
        different = true;
        add("chart-cache-mismatch", "warning", where, `Series ${binding.series} (${binding.ref}) differs from the saved worksheet values: ${stale} stale and ${missing} missing chart points. First difference: ${first}.`, "Recalculate and save a copy with refreshed chart data, then preview the saved copy.");
      }
      if (values.length) {
        if (!different && !nonzero && !pending && values.every((v) => v === 0)) {
          if (hasPlaceholders) waiting();
          else add("chart-empty", "warning", where, "The chart shows only zeros.", "Check the cells the chart reads.");
        }
        continue;
      }
      if (numeric || pending) continue;
      if (hasPlaceholders && checked) waiting();
      else if (checked === chart.valueBindings.length) add("chart-empty", "error", where, "The chart has no numeric values in its saved points or readable source cells.", "Point the chart at the cells with the figures, or leave the chart out until there is data.");
    }
  }
  return out;
}

/** One line per sheet: used range, values and formulas, tables, charts, print setup. */
export function outlineWorkbook(model: WorkbookModel): string[] {
  return model.sheets.map((s) => {
    const parts: string[] = [];
    if (s.cells.length) {
      const rows = s.cells.map((c) => c.row);
      const cols = s.cells.map((c) => c.col);
      parts.push(`${colName(Math.min(...cols))}${Math.min(...rows)}:${colName(Math.max(...cols))}${Math.max(...rows)}`);
      const formulas = s.cells.filter((c) => c.formula !== undefined).length;
      parts.push(`${s.cells.length - formulas} values, ${formulas} formulas`);
      const labels = s.cells.filter((c) => c.kind === "text" && c.col === Math.min(...cols)).slice(0, 4).map((c) => `"${c.text.slice(0, 30)}"`);
      if (labels.length) parts.push(`labels ${labels.join(", ")}`);
    } else parts.push("empty");
    for (const t of s.tables) parts.push(`table "${t.name}" ${t.ref} (${t.columns} columns)`);
    for (const c of s.charts) parts.push(`${c.type} chart${c.title ? ` "${c.title}"` : ""}, ${c.series.length} series`);
    if (s.freeze) parts.push(`frozen at ${s.freeze}`);
    if (s.fitToPage) parts.push("prints fit to width");
    return `Sheet "${s.name}"${s.hidden ? " (hidden)" : ""}: ${parts.join("; ")}`;
  });
}

/** Level 1 for a workbook. */
export async function previewWorkbook(bytes: Uint8Array): Promise<PreviewDraft & { model: WorkbookModel }> {
  const model = await parseWorkbook(bytes);
  const texts = model.sheets.filter((s) => !s.hidden).flatMap((s) => s.cells.filter((c) => c.kind === "text").map((c) => ({ text: c.text, location: loc(s.name, c.ref) })));
  const findings = [...(await checkWorkbook(model, bytes)), ...(await workbookDesignFindings(model, bytes)), ...placeholderFindings(texts), ...fontFindings(model.fonts)];
  return { model, count: model.sheets.length, outline: outlineWorkbook(model), findings };
}

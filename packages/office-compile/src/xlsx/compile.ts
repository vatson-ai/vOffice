import {
  type CellStyle,
  type CellValue,
  FONT_FAMILY,
  hasPlaceholder,
  layoutWorkbookSpec,
  luminance,
  PALETTE,
  PER_UNIT_HEADER,
  placeholderColorOn,
  showPlaceholders,
  formatCellRef,
  parseCellRef,
  parseQualifiedRange,
  parseRangeRef,
  type SheetSpec,
  type TableSpec,
  type WorkbookChartSpec,
  type WorkbookSpec,
  TYPE_SCALE,
} from "@vatsonai/office-spec";
import * as X from "wasm-xlsxwriter";
import { chartPalette, textWidth } from "../pptx/layout";
import { chartPageBreaks, type ChartSize, defaultRowPx, lastUsedRow, placeCharts, placeNotes, sheetSizes } from "./geometry";
import { accountingFormat, isAmountFormat, percentDecimals, percentFormat } from "./number-formats";
import { columnMoneyFormat, moneyStyle } from "./money";
import { finishMetadata, type Provenance } from "../metadata";
import { literalChartText, postProcessWorkbook } from "./post-pass";
import { columnPx, DEFAULT_COL_PX, planPrintLayout, printedWidthPx } from "./print";
import { FormatCache, resolveStyle, rgb } from "./styles";
import { expandWaterfalls, WATERFALL_BASE } from "./waterfall";
import { withWaitingNotes } from "./chart-data";
import { headerRowHeight, isFigureColumn, isFigureFormat, needsLeadIndent, RIGHT_HEADER_INDENT } from "./table-layout";

// WorkbookSpec -> .xlsx bytes. wasm-xlsxwriter (rust_xlsxwriter) writes cells,
// formats, tables, merges, notes, names and native charts; a zip post-pass adds
// what the binding lacks (tab colours, conditional formats, data validation).
// Cached formula values are 0 here: `buildWorkbook` recalculates.

const TOTAL_LABEL: Record<string, string> = {
  hu: "Összesen",
  cs: "Celkem",
  sk: "Spolu",
  pl: "Razem",
  sl: "Skupaj",
  hr: "Ukupno",
  sr: "Ukupno",
  de: "Summe",
  ro: "Total",
  bg: "Общо",
};

export function totalLabel(locale: string): string {
  return TOTAL_LABEL[locale.slice(0, 2).toLowerCase()] ?? "Total";
}

export interface CompileWorkbookOptions {
  /** Opt-in machine-readable provenance (custom document properties). Default off. */
  provenance?: Provenance;
}

/** Requires a spec that passed `parseWorkbookSpec` (normalised, semantically checked). */
export async function compileWorkbook(written: WorkbookSpec, opts: CompileWorkbookOptions = {}): Promise<Uint8Array> {
  // Title row, attached header rows, months with their year (idempotent: a laid-out spec stays as it is).
  const laid = expandWaterfalls(layoutWorkbookSpec(withWaitingNotes(written)));
  // One font on every cell and chart: the spec's, else the design default (Calibri 11).
  const spec: WorkbookSpec = { ...laid, font: { name: laid.font?.name ?? FONT_FAMILY, size: laid.font?.size ?? TYPE_SCALE.workbook.body } };
  const wb = new X.Workbook();
  const formats = new FormatCache(spec.font);
  const named = new Map<string, CellStyle>((spec.styles ?? []).map(({ id, ...s }) => [id, s]));
  const sheetByLower = new Map(spec.sheets.map((s) => [s.name.toLowerCase(), s.name]));

  // Empty cells and row heights follow the default format.
  wb.setDefaultFormat(formats.get({}), defaultRowPx(spec.font!.size!), DEFAULT_COL_PX);
  if (spec.title) {
    wb.setProperties(new X.DocProperties().setTitle(spec.title));
  }

  const breaks = new Map<string, number[]>();
  for (const sheet of spec.sheets) {
    const ws = wb.addWorksheet();
    ws.setName(sheet.name);
    breaks.set(sheet.name, writeSheet(ws, sheet, { spec, formats, named, sheetByLower }));
  }
  for (const n of spec.names ?? []) {
    wb.defineName(n.name, `=${n.ref}`);
  }
  return finishMetadata(await postProcessWorkbook(wb.saveToBufferSync(), spec, breaks), opts.provenance);
}

interface Ctx {
  spec: WorkbookSpec;
  formats: FormatCache;
  named: ReadonlyMap<string, CellStyle>;
  sheetByLower: ReadonlyMap<string, string>;
}

/** Writes one sheet and returns the rows (0-based) that start a new printed page. */
function writeSheet(ws: X.Worksheet, sheet: SheetSpec, ctx: Ctx): number[] {
  const { formats, named } = ctx;
  // Money and amounts in the accounting style; every plain percent on the sheet at one precision.
  const percent = percentDecimals([
    ...sheet.cells.map((c) => resolveStyle(c.role, c.style, named).numFmt),
    ...(sheet.tables ?? []).flatMap((t) => t.columns.map((c) => c.numFmt)),
  ]);
  const accounting = ctx.spec.accounting !== false;
  formats.numFmt = (f) => percentFormat(accounting ? accountingFormat(f, ctx.spec.locale) : f, percent);

  const sizes = sheetSizes(sheet, named, ctx.spec.font!.size!, ctx.spec.locale);
  const { widths, headerLines } = sizes;
  const placed = placeCharts(sheet, sizes);
  const notes = placeNotes(sheet, sizes, placed.map((p) => p.box), NOTE_STYLE.fontSize!, ctx.spec.font!.size!, printedWidthPx(sheet, widths, ctx.spec.locale));
  for (const n of notes.notes) {
    if (n.lines > 1) sizes.heights.set(n.row, Math.max(sizes.heights.get(n.row) ?? 0, headerRowHeight(n.lines, NOTE_STYLE.fontSize!)));
  }
  for (const [col, width] of widths) ws.setColumnWidth(col, width);
  for (const [row, height] of sizes.heights) ws.setRowHeight(row, height);
  for (const col of sizes.hidden) {
    // Width 0 hides a column, and the engine places charts and comments past it. The file keeps
    // the width set before it, but not the default one: 1 px more brings the column back visible.
    if (columnPx(widths.get(col) ?? 8.43) === DEFAULT_COL_PX) ws.setColumnWidth(col, 8.5);
    ws.setColumnWidth(col, 0);
  }

  const freeze = sheet.freeze ?? defaultFreeze(sheet);
  if (freeze && (freeze.rows > 0 || freeze.cols > 0)) {
    ws.setFreezePanes(freeze.rows, freeze.cols);
  }
  // A sheet laid out as a report (a table or a row of headers) reads cleaner without the cell grid.
  if (!(sheet.gridlines ?? !isReportSheet(sheet))) ws.setScreenGridlines(false);
  const noteShift = (sheet.notes?.length ?? 0) + 1;
  const lastNote = notes.notes.at(-1);
  const print = planPrintLayout(sheet, widths, ctx.spec.locale, sizes, lastNote && { last: lastNote.row, at: notes.at, shift: noteShift });
  ws.setPaperSize(print.paper);
  if (print.landscape) ws.setLandscape();
  if (print.fitPage) ws.setPrintFitToPages(1, 1);
  else if (print.fitWidth) ws.setPrintFitToPages(1, 0);
  if (sheet.print?.repeatRows) ws.setRepeatRows(0, sheet.print.repeatRows - 1);
  if (sheet.print?.repeatCols) ws.setRepeatColumns(0, sheet.print.repeatCols - 1);
  if (sheet.print?.gridlines) ws.setPrintGridlines(true);
  if (sheet.print?.centre ?? true) ws.setPrintCenterHorizontally(true);
  if (sheet.autofilter) {
    const r = parseRangeRef(sheet.autofilter)!;
    ws.autofilter(r.start.row, r.start.col, r.end.row, r.end.col);
  }

  const cellByRef = new Map(sheet.cells.map((c) => [c.ref.replaceAll("$", "").toUpperCase(), c]));

  // Merges first: the engine lets the top-left cell be written afterwards with any type.
  // A merge that crosses a table is left out: Excel refuses such a file (the review flags it as W7).
  const tableRanges = (sheet.tables ?? []).flatMap((t) => {
    const at = parseCellRef(t.at);
    return at ? [{ r0: at.row, c0: at.col, r1: at.row + t.rows.length + (t.totalsRow ? 1 : 0), c1: at.col + t.columns.length - 1 }] : [];
  });
  for (const m of sheet.merges ?? []) {
    const r = parseRangeRef(m)!;
    if (tableRanges.some((t) => r.start.row <= t.r1 && r.end.row >= t.r0 && r.start.col <= t.c1 && r.end.col >= t.c0)) continue;
    const topLeft = cellByRef.get(formatCellRef(r.start));
    const fmt = formats.get(resolveStyle(topLeft?.role, topLeft?.style, named));
    ws.mergeRange(r.start.row, r.start.col, r.end.row, r.end.col, "", fmt);
  }

  for (const [ref, endCol] of sizes.spans) {
    const { row, col } = parseCellRef(ref)!;
    const cell = cellByRef.get(ref);
    ws.mergeRange(row, col, row, endCol, "", formats.get({ valign: "top", ...resolveStyle(cell?.role, cell?.style, named), wrap: true }));
  }

  const groupLabels = new Set((sheet.merges ?? []).map((m) => parseRangeRef(m)!).filter((r) => r.end.row > r.start.row).map((r) => formatCellRef(r.start)));
  const styleOf = (c: SheetSpec["cells"][number]) => resolveStyle(c.role ?? (c.formula ? "calc" : undefined), c.style, named);
  for (const cell of sheet.cells) {
    const { row, col } = parseCellRef(cell.ref)!;
    let style = styleOf(cell);
    const placeholder = cell.placeholder === true || (typeof cell.value === "string" && hasPlaceholder(cell.value));
    if (sizes.wrap.has(cell.ref.replaceAll("$", "").toUpperCase())) style = { ...style, wrap: true };
    const ref = formatCellRef({ row, col });
    if (!style.valign && (sizes.spans.has(ref) || (sizes.topRows.has(row) && !groupLabels.has(ref)))) style = { ...style, valign: "top" };
    if (cell.role === "header" && !style.align) {
      // A header over a figure sits right like the figures under it (the first filled cell below, past blank rows).
      const below = firstFilledBelow(cellByRef, row, col);
      if (below && isFigureCell(below.value, below.formula, styleOf(below).numFmt)) style = { ...style, align: "right" };
    }
    if (cell.role === "header") {
      const own = typeof cell.style === "string" ? named.get(cell.style) : cell.style;
      if (inHeaderRow(cellByRef, row, col)) {
        // A row of column headers reads as one dark band (white bold text), unless the spec gives
        // it a strong colour of its own; a pale header fill reads as unfinished and is replaced.
        if (!own?.fill || luminance(own.fill) > PALE_FILL) style = { ...style, ...HEADER_BAND };
      } else if (!own?.fill && !own?.border) {
        // A lone header is a section label ("Assumptions"): bold, with no grey fill cut off at its column edge.
        const { fill: _fill, border: _border, ...rest } = style;
        style = rest;
      }
    } else if (inHeaderBandRow(cellByRef, row, col)) {
      // The label cell that opens a row of column headers ("EUR", "Cost line") joins the band.
      const own = typeof cell.style === "string" ? named.get(cell.style) : cell.style;
      if (!own?.fill || luminance(own.fill) > PALE_FILL) style = { ...style, ...HEADER_BAND };
    }
    style = moneyStyle(style, cell, cellByRef, row, col, ctx.spec.locale);
    // A left-aligned text cell right of a right-aligned one gets a one-level indent, so the two
    // do not run together ("Variance %Flag"), the same rule tables follow (`needsLeadIndent`).
    if (!style.indent && (!style.align || style.align === "left") && !sitsRight(cell, style, cellByRef, styleOf)) {
      const left = col > 0 ? cellByRef.get(formatCellRef({ row, col: col - 1 })) : undefined;
      if (left && sitsRight(left, styleOf(left), cellByRef, styleOf)) style = { ...style, indent: 1 };
    }
    if (placeholder) style = placeholderStyle(style);
    const fmt = formats.get(style);
    const value = typeof cell.value === "string" ? showPlaceholders(cell.value) : cell.value;
    if (cell.formula) {
      writeFormula(ws, row, col, cell.formula, fmt);
    } else {
      writeValue(ws, row, col, value, fmt, cell.style !== undefined || cell.role !== undefined || placeholder);
    }
    const note = placeholder ? [PLACEHOLDER_NOTE, cell.note].filter(Boolean).join("\n") : cell.note;
    if (note) {
      ws.insertNote(row, col, new X.Note(note).addAuthorPrefix(false));
    }
  }

  for (const table of sheet.tables ?? []) writeTable(ws, table, ctx, (headerLines.get(table) ?? 1) > 1, sizes.topRows);
  for (const n of notes.notes) {
    const fmt = formats.get(n.lines > 1 ? { ...NOTE_STYLE, wrap: true, valign: "top" } : NOTE_STYLE);
    if (n.lines > 1 && n.endCol > 0) ws.mergeRange(n.row, 0, n.row, n.endCol, "", fmt);
    ws.writeStringWithFormat(n.row, 0, n.text, fmt);
  }
  const shiftOf = (row: number) => (row >= notes.at ? noteShift : 0);
  (sheet.charts ?? []).forEach((chart, i) => insertChart(ws, sheet, chart, ctx, placed[i]!.size, shiftOf(placed[i]!.box.start.row)));
  if (print.fitPage) return [];
  const printed = placed.map((p) => ({ row: p.box.start.row + shiftOf(p.box.start.row), height: p.size.height }));
  return chartPageBreaks(sheet, named, sizes, ctx.spec.font!.size!, printed, print.pagePx);
}

/** A note line under the sheet's tables: small, italic, grey. */
export const NOTE_STYLE: CellStyle = { italic: true, fontColor: PALETTE.muted, fontSize: TYPE_SCALE.workbook.note };

/** The first row (0-based) holding two or more header cells side by side, or -1. */
function headerRow(sheet: SheetSpec): number {
  const byRow = new Map<number, number>();
  for (const c of sheet.cells) {
    if (c.role !== "header") continue;
    const at = parseCellRef(c.ref);
    if (at) byRow.set(at.row, (byRow.get(at.row) ?? 0) + 1);
  }
  const rows = [...byRow].filter(([, n]) => n >= 2).map(([r]) => r);
  return rows.length ? Math.min(...rows) : -1;
}

/** A sheet with a table or a row of column headers: it is read as a report, so the grid is hidden by default. */
export function isReportSheet(sheet: SheetSpec): boolean {
  return (sheet.tables?.length ?? 0) > 0 || headerRow(sheet) >= 0;
}

/** Data rows under a header before the header row is frozen by default (about one screen). */
const FREEZE_AFTER_ROWS = 20;

/**
 * Frozen rows when the spec sets none: the rows down to the first header row
 * (a table's or a loose one), when more than a screen of rows follows it, so
 * the column names stay in view while scrolling. A header far down the sheet
 * is left alone: freezing it would pin half the window.
 */
export function defaultFreeze(sheet: SheetSpec): { rows: number; cols: number } | undefined {
  const tableHeaders = (sheet.tables ?? []).map((t) => parseCellRef(t.at)!.row);
  const loose = headerRow(sheet);
  const header = Math.min(...tableHeaders, loose >= 0 ? loose : Number.POSITIVE_INFINITY);
  if (!Number.isFinite(header) || header > 10) return undefined;
  return lastUsedRow(sheet) - header > FREEZE_AFTER_ROWS ? { rows: header + 1, cols: 0 } : undefined;
}

/** How far down a header looks for the first filled cell of its column. */
const HEADER_LOOKDOWN_ROWS = 30;

function firstFilledBelow(cells: ReadonlyMap<string, SheetSpec["cells"][number]>, row: number, col: number) {
  for (let r = row + 1; r <= row + HEADER_LOOKDOWN_ROWS; r++) {
    const c = cells.get(formatCellRef({ row: r, col }));
    if (c && (c.formula || (c.value !== undefined && c.value !== null && c.value !== ""))) return c;
  }
  return undefined;
}

/** A header fill lighter than this (relative luminance) is pale: it reads as no header at all. */
export const PALE_FILL = 0.6;

/** Column headers in a row: dark blue band, white bold text (11.4:1). */
export const HEADER_BAND: CellStyle = { fill: PALETTE.accent, fontColor: PALETTE.onAccent, bold: true };

/** A header cell with a header cell beside it: part of a row of column headers, not a lone title. */
function inHeaderRow(cells: ReadonlyMap<string, SheetSpec["cells"][number]>, row: number, col: number): boolean {
  return [col - 1, col + 1].some((c) => c >= 0 && cells.get(formatCellRef({ row, col: c }))?.role === "header");
}

/** A text cell, not a header itself, directly left of a row of at least two header cells. */
function inHeaderBandRow(cells: ReadonlyMap<string, SheetSpec["cells"][number]>, row: number, col: number): boolean {
  const self = cells.get(formatCellRef({ row, col }));
  if (!self || typeof self.value !== "string" || self.formula || self.role === "note" || self.role === "input") return false;
  const right = (k: number) => cells.get(formatCellRef({ row, col: col + k }))?.role === "header";
  return right(1) && right(2);
}

/** True when a loose cell's content sits at its right edge: an explicit right align, a figure, or a header over figures. */
function sitsRight(
  cell: SheetSpec["cells"][number],
  style: CellStyle,
  cells: ReadonlyMap<string, SheetSpec["cells"][number]>,
  styleOf: (c: SheetSpec["cells"][number]) => CellStyle,
): boolean {
  if (style.align) return style.align === "right";
  const at = parseCellRef(cell.ref);
  if (!at) return false;
  if (cell.role === "header") {
    const below = firstFilledBelow(cells, at.row, at.col);
    return !!below && isFigureCell(below.value, below.formula, styleOf(below).numFmt);
  }
  const empty = !cell.formula && (cell.value === undefined || cell.value === null || cell.value === "");
  return !empty && isFigureCell(cell.value, cell.formula, style.numFmt);
}

/**
 * How a placeholder cell looks: bold dark red text and no fill of its own, so it reads
 * "fill me in" without a heavy block of colour; an input keeps its input fill. In a
 * dark header band the text turns light coral.
 */
export const PLACEHOLDER_STYLE: CellStyle = { fontColor: PALETTE.placeholder, bold: true };

/** The placeholder look over a resolved style: light coral on a dark fill, dark red elsewhere. */
export function placeholderStyle(style: CellStyle): CellStyle {
  return { ...style, ...PLACEHOLDER_STYLE, fontColor: style.fill ? placeholderColorOn(style.fill) : PALETTE.placeholder };
}
/** The comment every placeholder cell carries (before the cell's own note). */
export const PLACEHOLDER_NOTE = "Placeholder: replace with the real value.";

/** Functions that only return a number (or an error). */
const NUMBER_FUNCTIONS = new Set(
  "ABS AVERAGE AVERAGEIF AVERAGEIFS COUNT COUNTA COUNTBLANK COUNTIF COUNTIFS INT MAX MEDIAN MIN MOD PRODUCT ROUND ROUNDDOWN ROUNDUP SQRT SUBTOTAL SUM SUMIF SUMIFS SUMPRODUCT".split(" "),
);

/** True for arithmetic and sums ("C2+C3", "SUM(C2:C9)"). A lone reference, a join or a choice can give text. */
function givesNumber(formula: string): boolean {
  const bare = formula.replace(/^=/, "").replace(/"[^"]*"/g, "0").replace(/'[^']*'!/g, "");
  if (/[&<>={}[\]]/.test(bare)) return false;
  const calls = [...bare.matchAll(/([A-Za-z_][\w.]*)\(/g)].map((m) => m[1]!.toUpperCase());
  return calls.every((name) => NUMBER_FUNCTIONS.has(name)) && (calls.length > 0 || /[-+*/^]/.test(bare));
}

/** A literal number, a number or formula with a non-text number format, or a formula that only gives a number. */
function isFigureCell(value: CellValue | undefined, formula: string | undefined, numFmt: string | undefined): boolean {
  if (numFmt) return isFigureFormat(numFmt);
  return formula ? givesNumber(formula) : typeof value === "number";
}

/** Functions that return an array: the engine writes them as dynamic-array formulas. */
const DYNAMIC_FUNCTIONS = /(?<![A-Za-z0-9_.])(?:_xlfn\.(?:_xlws\.)?)?(?:ANCHORARRAY|BYCOL|BYROW|CHOOSECOLS|CHOOSEROWS|DROP|EXPAND|FILTER|HSTACK|LAMBDA|MAKEARRAY|MAP|RANDARRAY|REDUCE|SCAN|SEQUENCE|SINGLE|SORTBY|SORT|TAKE|TEXTSPLIT|TOCOL|TOROW|UNIQUE|VSTACK|WRAPCOLS|WRAPROWS|XLOOKUP)\s*\(/i;

/** True when the formula calls a function that returns an array (text in quotes aside). */
export function isDynamicFormula(formula: string): boolean {
  return DYNAMIC_FUNCTIONS.test(formula.replace(/"[^"]*"/g, '""'));
}

/**
 * A formula with its format. The engine writes a dynamic-array formula without
 * the cell's format when it is given as a plain formula, so those go through
 * its dynamic-formula call, which keeps it.
 */
function writeFormula(ws: X.Worksheet, row: number, col: number, formula: string, fmt: X.Format) {
  const f = new X.Formula(`=${formula.replace(/^=/, "")}`);
  if (isDynamicFormula(formula)) ws.writeDynamicFormulaWithFormat(row, col, row, col, f, fmt);
  else ws.writeFormulaWithFormat(row, col, f, fmt);
}

function writeValue(
  ws: X.Worksheet,
  row: number,
  col: number,
  value: CellValue | undefined,
  fmt: X.Format,
  styled: boolean,
) {
  if (typeof value === "number") {
    ws.writeNumberWithFormat(row, col, value, fmt);
  } else if (typeof value === "boolean") {
    ws.writeBooleanWithFormat(row, col, value, fmt);
  } else if (typeof value === "string" && value !== "") {
    ws.writeStringWithFormat(row, col, value, fmt);
  } else if (styled) {
    ws.writeBlank(row, col, fmt);
  }
}

const TOTAL_FN: Record<string, () => X.TableFunction> = {
  sum: () => X.TableFunction.sum(),
  average: () => X.TableFunction.average(),
  count: () => X.TableFunction.count(),
  min: () => X.TableFunction.min(),
  max: () => X.TableFunction.max(),
};

const TOP = { valign: "top" as const };

function writeTable(ws: X.Worksheet, table: TableSpec, ctx: Ctx, wrapHeader: boolean, topRows: ReadonlySet<number>) {
  const { formats, spec } = ctx;
  const at = parseCellRef(table.at)!;
  const dataRows = Math.max(table.rows.length, 1);
  const lastRow = at.row + dataRows + (table.totalsRow ? 1 : 0);
  const lastCol = at.col + table.columns.length - 1;

  const numFmtOf = (i: number) => columnMoneyFormat(table.columns[i].header, table.columns[i].numFmt, isFigureColumn(table, i), spec.locale);
  const columnFormat = (i: number, formula: boolean, placeholder = false, top = false) => {
    const c = table.columns[i];
    const fmt = numFmtOf(i);
    const own = { ...(fmt ? { numFmt: fmt } : {}), ...(needsLeadIndent(table, i) ? { indent: 1 } : {}), ...(top ? TOP : {}) };
    const style = resolveStyle(c.role ?? (formula ? "calc" : undefined), own, ctx.named);
    return formats.get(placeholder ? placeholderStyle(style) : style);
  };

  // The header is the same dark band as loose header rows (white bold on the accent):
  // the table style's own header is light in Excel and missing in LibreOffice.
  // Figure headers sit right like their figures; text headers follow their column's indent.
  const headerFormat = (i: number) =>
    formats.get({
      ...HEADER_BAND,
      ...(isFigureColumn(table, i) ? { align: "right" as const, indent: RIGHT_HEADER_INDENT } : {}),
      ...(needsLeadIndent(table, i) ? { indent: 1 } : {}),
      ...(wrapHeader ? { wrap: true, valign: "bottom" as const } : {}),
    });
  const columns = table.columns.map((c, i) => {
    let col = new X.TableColumn().setHeader(c.header).setHeaderFormat(headerFormat(i)).setFormat(columnFormat(i, false));
    if (table.totalsRow) {
      const total = columnTotal(table, i, spec.locale);
      const fn = total && total !== "none" ? TOTAL_FN[total] : undefined;
      if (fn) col = col.setTotalFunction(fn());
      else if (i === 0) col = col.setTotalLabel(totalLabel(spec.locale));
    }
    return col;
  });

  let t = new X.Table()
    .setColumns(columns)
    .setStyle(X.TableStyle.Medium2)
    .setBandedRows(table.banded ?? true)
    .setTotalRow(table.totalsRow ?? false);
  if (table.name) t = t.setName(table.name);
  ws.addTable(at.row, at.col, lastRow, lastCol, t);

  table.rows.forEach((cells, r) => {
    cells.forEach((cell, i) => {
      const row = at.row + 1 + r;
      const col = at.col + i;
      const top = topRows.has(row);
      if (cell && typeof cell === "object") {
        writeFormula(ws, row, col, cell.formula, columnFormat(i, true, false, top));
      } else if (typeof cell === "string" && hasPlaceholder(cell)) {
        writeValue(ws, row, col, showPlaceholders(cell), columnFormat(i, false, true, top), false);
        ws.insertNote(row, col, new X.Note(PLACEHOLDER_NOTE).addAuthorPrefix(false));
      } else {
        writeValue(ws, row, col, cell, columnFormat(i, false, false, top), false);
      }
    });
  });
  if (table.totalsRow) writeTotalsRow(ws, table, lastRow, at.col, ctx, topRows.has(lastRow));
}

/**
 * A column's totals-row function: the spec's, else a sum under a money column
 * (an amount format, or a header that names a currency), else none. A totals
 * row with blank cells under every amount looked unfinished.
 */
export function columnTotal(table: TableSpec, i: number, locale: string): TableSpec["columns"][number]["total"] {
  const c = table.columns[i];
  if (c.total) return c.total;
  if (i === 0 || !isFigureColumn(table, i) || PER_UNIT_HEADER.test(c.header)) return undefined;
  const fmt = columnMoneyFormat(c.header, c.numFmt, true, locale);
  return fmt && isAmountFormat(fmt) ? "sum" : undefined;
}

/** SUBTOTAL codes the engine uses for a table totals row (ignore hidden rows). */
const TOTAL_CODE: Record<string, number> = { sum: 109, average: 101, count: 103, max: 104, min: 105 };

/** Structured-reference column name: `'`, `#`, `[` and `]` are escaped with a `'`. */
const structuredColumn = (header: string) => header.replace(/['#[\]]/g, "'$&");

/**
 * Rewrites the totals row the engine wrote. The engine gives each total the
 * column's data format, so a total under an input column came out blue and none
 * of them bold (LibreOffice ignores the table style's total look). A total is
 * black and bold whatever its column's role; the column's number format stays.
 */
function writeTotalsRow(ws: X.Worksheet, table: TableSpec, row: number, firstCol: number, ctx: Ctx, top: boolean) {
  table.columns.forEach((c, i) => {
    const col = firstCol + i;
    const numFmt = columnMoneyFormat(c.header, c.numFmt, isFigureColumn(table, i), ctx.spec.locale);
    const own = { ...(numFmt ? { numFmt } : {}), ...(needsLeadIndent(table, i) ? { indent: 1 } : {}), ...(top ? TOP : {}) };
    const fmt = ctx.formats.get(resolveStyle("total", own, ctx.named));
    const total = columnTotal(table, i, ctx.spec.locale);
    const code = total && total !== "none" ? TOTAL_CODE[total] : undefined;
    if (code) {
      ws.writeFormulaWithFormat(row, col, new X.Formula(`=SUBTOTAL(${code},[${structuredColumn(c.header)}])`), fmt);
    } else if (i === 0) {
      ws.writeStringWithFormat(row, col, totalLabel(ctx.spec.locale), fmt);
    } else {
      ws.writeBlank(row, col, fmt);
    }
  });
}

/** Default chart colours: the two accents first, then blends that can be told apart, as in decks. */
const chartColors = (n: number) => chartPalette({ ...PALETTE, paper: "FFFFFF" }, n);
/** Slices beyond this many keep the colour of the program that opens the file. */
const MAX_COLORED_SLICES = 60;

/** Engine chart type per spec type: [plain, stacked, 100 % stacked]. Waterfalls arrive expanded to stacked columns. */
const CHART_TYPE: Record<WorkbookChartSpec["type"], [X.ChartType, X.ChartType, X.ChartType]> = {
  column: [X.ChartType.Column, X.ChartType.ColumnStacked, X.ChartType.ColumnPercentStacked],
  bar: [X.ChartType.Bar, X.ChartType.BarStacked, X.ChartType.BarPercentStacked],
  line: [X.ChartType.Line, X.ChartType.LineStacked, X.ChartType.LinePercentStacked],
  area: [X.ChartType.Area, X.ChartType.AreaStacked, X.ChartType.AreaPercentStacked],
  pie: [X.ChartType.Pie, X.ChartType.Pie, X.ChartType.Pie],
  doughnut: [X.ChartType.Doughnut, X.ChartType.Doughnut, X.ChartType.Doughnut],
  scatter: [X.ChartType.ScatterStraightWithMarkers, X.ChartType.ScatterStraightWithMarkers, X.ChartType.ScatterStraightWithMarkers],
  waterfall: [X.ChartType.ColumnStacked, X.ChartType.ColumnStacked, X.ChartType.ColumnStacked],
};

const grouping = (stacked: WorkbookChartSpec["stacked"]) => (stacked === "percent" ? 2 : stacked ? 1 : 0);

const LEGEND: Record<"bottom" | "right" | "top", X.ChartLegendPosition> = {
  bottom: X.ChartLegendPosition.Bottom,
  right: X.ChartLegendPosition.Right,
  top: X.ChartLegendPosition.Top,
};

function chartRange(ref: string, ownSheet: string, ctx: Ctx): X.ChartRange {
  const q = parseQualifiedRange(ref)!;
  const sheet = q.sheet ? ctx.sheetByLower.get(q.sheet.toLowerCase()) ?? q.sheet : ownSheet;
  return X.ChartRange.newFromRange(sheet, q.start.row, q.start.col, q.end.row, q.end.col);
}

/** Chart title sizes in points, largest first: a calm regular-weight title, a step above the axis text. */
const CHART_TITLE_LADDER = [13, 12, 11, 10] as const;
/** Space the chart frame keeps on each side of its title, in inches. */
const CHART_TITLE_PAD_IN = 0.2;

/**
 * Size of a workbook chart's title: the largest on the ladder at which the
 * title, measured per glyph, fits the chart's width on one line. Without
 * a size LibreOffice set "Budget and actual by cost line" at about 18 pt in a
 * six-column chart and wrapped it. A title too long even at 10 pt wraps at 10.
 */
export function chartTitlePt(title: string, chartWidthIn: number): number {
  const room = chartWidthIn - 2 * CHART_TITLE_PAD_IN;
  return CHART_TITLE_LADDER.find((pt) => textWidth(title, pt) <= room) ?? CHART_TITLE_LADDER[CHART_TITLE_LADDER.length - 1];
}

/** Series of a combo chart: the chart's own type, or column/line/area per series (not for bar, pie, doughnut or scatter). */
function seriesType(chart: WorkbookChartSpec, s: WorkbookChartSpec["series"][number]): WorkbookChartSpec["type"] {
  const mixable = chart.type === "column" || chart.type === "line" || chart.type === "area";
  return mixable && s.type ? s.type : chart.type;
}

/** A chart with at most this many points gets a value on every point by default. */
export const LABEL_MAX_POINTS = 8;

/** Cells in a range reference. */
function rangeSize(ref: string): number {
  const q = parseQualifiedRange(ref);
  return q ? (q.end.row - q.start.row + 1) * (q.end.col - q.start.col + 1) : Number.POSITIVE_INFINITY;
}

/**
 * The number format of a series' first value cell: its cell style (with a
 * currency the header names), its table column's format, or `#,##0` when every
 * value is a whole number typed in. Undefined when it cannot be known.
 */
/** A number format that shows a date: d, m or y outside quotes and brackets, and no digit placeholders. */
export function isDateFormat(fmt: string): boolean {
  const bare = fmt.replace(/"[^"]*"?|\[[^\]]*\]?|\\./g, "");
  return /[dmy]/i.test(bare) && !/[0#?]/.test(bare);
}

function sourceNumFmt(ref: string, ownSheet: string, ctx: Ctx): string | undefined {
  const q = parseQualifiedRange(ref);
  if (!q) return undefined;
  const name = q.sheet ? ctx.sheetByLower.get(q.sheet.toLowerCase()) ?? q.sheet : ownSheet;
  const sheet = ctx.spec.sheets.find((s) => s.name === name);
  if (!sheet) return undefined;
  const cellByRef = new Map(sheet.cells.map((c) => [c.ref.replaceAll("$", "").toUpperCase(), c]));
  const values: unknown[] = [];
  for (let row = q.start.row; row <= q.end.row; row++) {
    for (let col = q.start.col; col <= q.end.col; col++) {
      const cell = cellByRef.get(formatCellRef({ row, col }));
      if (cell) {
        const style = moneyStyle(resolveStyle(cell.role ?? (cell.formula ? "calc" : undefined), cell.style, ctx.named), cell, cellByRef, row, col, ctx.spec.locale);
        if (style.numFmt) return style.numFmt;
        values.push(cell.formula ? undefined : cell.value);
        continue;
      }
      const table = (sheet.tables ?? []).find((t) => {
        const at = parseCellRef(t.at)!;
        return row > at.row && row <= at.row + t.rows.length && col >= at.col && col < at.col + t.columns.length;
      });
      if (!table) return undefined;
      const at = parseCellRef(table.at)!;
      const i = col - at.col;
      const fmt = columnMoneyFormat(table.columns[i]!.header, table.columns[i]!.numFmt, isFigureColumn(table, i), ctx.spec.locale);
      if (fmt) return fmt;
      const v = table.rows[row - at.row - 1]?.[i];
      values.push(v && typeof v === "object" ? undefined : v);
    }
  }
  return values.length && values.every((v) => typeof v === "number" && Number.isInteger(v)) ? "#,##0" : undefined;
}

/**
 * Percent labels on a pie or doughnut, on by default up to `LABEL_MAX_POINTS`
 * slices. The white box keeps them readable on every slice, also when a template
 * or a person recolours it. On a pie the program moves the label of a thin slice
 * outside. A ring has no such place, so its number format hides shares under 3%.
 */
function shareLabels(spec: WorkbookChartSpec, type: "pie" | "doughnut"): X.ChartDataLabel | undefined {
  if (!(spec.showValues ?? rangeSize(spec.series[0]!.values) <= LABEL_MAX_POINTS)) return undefined;
  const label = new X.ChartDataLabel()
    .showPercentage()
    .setNumFormat(type === "pie" ? '[=0]"";0%' : '[<0.03]"";0%')
    .setFont(new X.ChartFont().setSize(9).setColor(rgb(PALETTE.ink)))
    .setFormat(new X.ChartFormat().setSolidFill(new X.ChartSolidFill().setColor(rgb("FFFFFF"))));
  return type === "pie" ? label.setPosition(X.ChartDataLabelPosition.BestFit) : label;
}

/**
 * Value labels for a chart: on by default for a plain (not stacked, not combo,
 * single axis) column, bar or line chart with at most `LABEL_MAX_POINTS` points
 * whose number format is known. The post-pass then drops the value axis and its
 * grid, which only repeat the figures.
 */
function valueLabels(spec: WorkbookChartSpec, ownSheet: string, ctx: Ctx): X.ChartDataLabel | undefined {
  if (spec.type === "pie" || spec.type === "doughnut") return shareLabels(spec, spec.type);
  const plain = (spec.type === "column" || spec.type === "bar" || spec.type === "line") && !spec.stacked && spec.series.every((s) => !s.secondaryAxis && (!s.type || s.type === spec.type));
  const points = spec.series.reduce((n, s) => n + rangeSize(s.values), 0);
  if (spec.showValues === false || (spec.showValues === undefined && !(plain && points <= LABEL_MAX_POINTS))) return undefined;
  if (spec.type === "scatter" || spec.type === "waterfall") return undefined;
  const fmt = spec.yAxis?.numFmt ?? sourceNumFmt(spec.series[0]!.values, ownSheet, ctx);
  if (!fmt && spec.showValues === undefined) return undefined;
  let label = new X.ChartDataLabel()
    .showValue()
    .setPosition(spec.type === "line" ? X.ChartDataLabelPosition.Above : spec.stacked ? X.ChartDataLabelPosition.Center : X.ChartDataLabelPosition.OutsideEnd)
    .setFont(new X.ChartFont().setSize(9).setColor(rgb(PALETTE.ink)));
  if (fmt) label = label.setNumFormat(fmt);
  return label;
}

function insertChart(ws: X.Worksheet, sheet: SheetSpec, spec: WorkbookChartSpec, ctx: Ctx, size: ChartSize, rowShift: number) {
  const chart = new X.Chart(CHART_TYPE[spec.type][grouping(spec.stacked)]);
  const pie = spec.type === "pie" || spec.type === "doughnut";
  const mixable = !pie && spec.type !== "scatter" && spec.type !== "bar";
  // A combo chart: series of another type go into a second chart combined with this one (one other type at most).
  const otherType = mixable ? spec.series.map((s) => seriesType(spec, s)).find((t) => t !== spec.type) : undefined;
  const other = otherType ? new X.Chart(CHART_TYPE[otherType][otherType === "line" ? 0 : grouping(spec.stacked)]) : undefined;

  if (spec.title) {
    const pt = chartTitlePt(spec.title, size.width / 96);
    chart.title().setName(literalChartText(spec.title)).setFont(new X.ChartFont().unsetBold().setSize(pt).setColor(rgb(PALETTE.ink)));
  }
  const labels = valueLabels(spec, sheet.name, ctx);
  const palette = chartColors(spec.series.length);
  let secondary = false;
  for (const [i, s] of spec.series.entries()) {
    const type = mixable ? seriesType(spec, s) : spec.type;
    const target = other && type === otherType ? other : chart;
    const line = type === "line" || type === "scatter";
    let series = new X.ChartSeries().setValues(chartRange(s.values, sheet.name, ctx));
    if (spec.categories) series = series.setCategories(chartRange(spec.categories, sheet.name, ctx));
    if (s.name) series = series.setName(literalChartText(s.name));
    // Series take the palette's colours unless the spec names one: the chart matches the header band.
    const color = s.color ?? (pie ? undefined : palette[i]);
    if (s.name === WATERFALL_BASE) series = series.setFormat(new X.ChartFormat().setNoFill().setNoBorder());
    else if (color && !pie) {
      const format = line
        ? new X.ChartFormat().setLine(new X.ChartLine().setColor(rgb(color)).setWidth(2.25))
        : new X.ChartFormat().setSolidFill(new X.ChartSolidFill().setColor(rgb(color)));
      series = series.setFormat(format);
    }
    if (pie) {
      const slices = chartColors(Math.min(rangeSize(s.values), MAX_COLORED_SLICES));
      series = series.setPoints(slices.map((c) => new X.ChartPoint().setFormat(new X.ChartFormat().setSolidFill(new X.ChartSolidFill().setColor(rgb(c))).setBorder(new X.ChartLine().setColor(rgb("FFFFFF")).setWidth(0.75)))));
    }
    if (s.secondaryAxis && !pie && spec.type !== "scatter") {
      series = series.setSecondaryAxis(true);
      secondary = true;
    }
    if (labels) series = series.setDataLabel(labels);
    target.pushSeries(series);
  }
  if (other) chart.combine(other);

  if (!pie) {
    // In a bar chart the value axis is horizontal, which the engine calls the x axis.
    const valueAxis = spec.type === "bar" ? chart.xAxis() : chart.yAxis();
    const categoryAxis = spec.type === "bar" ? chart.yAxis() : chart.xAxis();
    if (spec.yAxis?.title) valueAxis.setName(spec.yAxis.title);
    if (spec.yAxis?.numFmt) valueAxis.setNumFormat(spec.yAxis.numFmt);
    if (spec.xAxis?.title) categoryAxis.setName(spec.xAxis.title);
    // Date categories: the axis shows the cells' date format, not serial numbers (46388).
    const categoryFmt = spec.categories && !pie && spec.type !== "scatter" ? sourceNumFmt(spec.categories, sheet.name, ctx) : undefined;
    if (categoryFmt && isDateFormat(categoryFmt)) categoryAxis.setNumFormat(categoryFmt);
    if (secondary) {
      // Set on both charts: the engine writes the second axis from whichever holds the secondary series.
      for (const holder of other ? [chart, other] : [chart]) {
        const y2 = holder.y2Axis();
        if (spec.y2Axis?.title) y2.setName(spec.y2Axis.title);
        if (spec.y2Axis?.numFmt) y2.setNumFormat(spec.y2Axis.numFmt);
      }
    }
  }

  const legend = spec.legend ?? (spec.series.length > 1 || pie ? "bottom" : "none");
  if (legend === "none") chart.legend().setHidden();
  else chart.legend().setPosition(LEGEND[legend]);

  chart.setWidth(size.width);
  chart.setHeight(size.height);
  const at = parseCellRef(spec.anchor)!;
  ws.insertChart(at.row + rowShift, at.col, chart);
}

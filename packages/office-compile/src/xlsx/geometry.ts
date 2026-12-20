import {
  type CellStyle,
  columnToIndex,
  formatCellRef,
  parseCellRef,
  parseRangeRef,
  type RangeAddress,
  rangesOverlap,
  type SheetSpec,
  type TableSpec,
  type WorkbookChartSpec,
} from "@vatsonai/office-spec";
import { fitLabels, labelWidth, wrapLines } from "./label-fit";
import { columnPx, DEFAULT_COL_PX, DEFAULT_ROW_PX, printedWidthPx, rowPx } from "./print";
import { fitHeader, headerRowHeight, isFigureColumn } from "./table-layout";
import { resolveStyle } from "./styles";
import { estimateColumnWidths, tableDataWidth } from "./widths";

// The sizes a sheet's columns and rows get in the file, and where its charts
// land on them. The compiler and the review both use these, so a chart the
// review calls clear of the data is clear of it in the file.

export interface SheetSizes {
  /** Column widths in character units (0-based column). */
  widths: Map<number, number>;
  /** Row heights in points, for rows that differ from the default (0-based row). */
  heights: Map<number, number>;
  /** Default row height in pixels. */
  rowPx: number;
  /** Lines each table's header needs. */
  headerLines: Map<TableSpec, number>;
  /** Cells (normalised ref) whose text wraps, with their line count. */
  wrap: Map<string, number>;
  /** Wrapped cells (normalised ref) that run over the empty cells to their right, with the last column (0-based) they take. */
  spans: Map<string, number>;
  /** Rows (0-based) whose cells all start at the top, beside a wrapped text. */
  topRows: ReadonlySet<number>;
  /** Hidden columns (0-based). Their width in `widths` is the one they get when shown again. */
  hidden: ReadonlySet<number>;
}

export function hiddenColumns(sheet: SheetSpec): ReadonlySet<number> {
  return new Set((sheet.columns ?? []).filter((c) => c.hidden).map((c) => columnToIndex(c.col.toUpperCase())));
}

/** True when two ranges share a cell in a column that shows. */
export function visiblyOverlap(a: RangeAddress, b: RangeAddress, hidden: ReadonlySet<number>): boolean {
  if (!rangesOverlap(a, b)) return false;
  const last = Math.min(a.end.col, b.end.col);
  for (let col = Math.max(a.start.col, b.start.col); col <= last; col++) if (!hidden.has(col)) return true;
  return false;
}

/** Default row height in pixels for a font size: 17 px (12.75 pt) up to 10 pt, 20 px (15 pt) at 11 pt, as Excel sets them. */
export function defaultRowPx(fontPt: number): number {
  return fontPt <= 10 ? 17 : Math.ceil(fontPt * 1.8);
}

export function sheetSizes(sheet: SheetSpec, named: ReadonlyMap<string, CellStyle>, fontPt: number, locale: string): SheetSizes {
  const explicit = new Map<number, number>();
  for (const c of sheet.columns ?? []) {
    if (c.width !== undefined) explicit.set(columnToIndex(c.col.toUpperCase()), c.width);
  }
  for (const t of sheet.tables ?? []) {
    const at = parseCellRef(t.at)!;
    t.columns.forEach((col, i) => {
      if (col.width !== undefined && !explicit.has(at.col + i)) explicit.set(at.col + i, col.width);
    });
    // A spec width over a table column is a floor: raised to its longest literal cell, so no text is cut.
    t.columns.forEach((_, i) => {
      const given = explicit.get(at.col + i);
      if (given !== undefined) explicit.set(at.col + i, Math.max(given, tableDataWidth(t, i)));
    });
  }
  const widths = new Map([...estimateColumnWidths(sheet, named), ...explicit]);
  const heights = new Map<number, number>();

  // A table header never clips: a narrow column wraps it (and grows to its longest word).
  const headerLines = new Map<TableSpec, number>();
  for (const t of sheet.tables ?? []) {
    const at = parseCellRef(t.at)!;
    let lines = 1;
    t.columns.forEach((c, i) => {
      const width = widths.get(at.col + i) ?? 8.43;
      const fit = fitHeader(c.header, width, isFigureColumn(t, i));
      if (fit.width > width) widths.set(at.col + i, fit.width);
      lines = Math.max(lines, fit.lines);
    });
    headerLines.set(t, lines);
    if (lines > 1) heights.set(at.row, headerRowHeight(lines, fontPt));
  }

  // A label outside tables with a filled cell to its right is not clipped: its column grows, or it wraps.
  const labels = fitLabels(sheet, named, widths, fontPt);
  for (const [col, width] of labels.widths) widths.set(col, width);
  const sizes: SheetSizes = { widths, heights, rowPx: defaultRowPx(fontPt), headerLines, wrap: labels.wrap, spans: new Map(), topRows: new Set(), hidden: hiddenColumns(sheet) };
  wrapLongTexts(sheet, named, sizes, fontPt, printedWidthPx(sheet, widths, locale));
  const labelRows = new Map<number, number>();
  for (const [ref, lines] of labels.wrap) {
    const row = parseCellRef(ref)!.row;
    labelRows.set(row, Math.max(labelRows.get(row) ?? 1, lines));
  }
  for (const [row, lines] of labelRows) heights.set(row, headerRowHeight(lines, fontPt));

  const given = new Map<number, number>();
  for (const r of sheet.rows ?? []) given.set(r.row - 1, Math.max(given.get(r.row - 1) ?? 0, r.height));
  if (given.size) {
    const text = textHeights(sheet, named, widths, labels.wrap, fontPt, given);
    for (const [row, height] of given) heights.set(row, Math.max(height, heights.get(row) ?? 0, text.get(row) ?? 0));
  }

  for (const [row, height] of heights) if (height > MAX_ROW_PT) heights.set(row, MAX_ROW_PT);
  sizes.topRows = topRows(sheet, named, sizes, fontPt);
  return sizes;
}

/** Tallest row Excel allows, in points. */
const MAX_ROW_PT = 409;
/** Text this large is a title: it stays on one line. */
const TITLE_PT = 13;
/** A text may run this much past the page on one line: the fitted print gets less than a tenth smaller. */
const PAGE_OVERRUN = 1.1;

/**
 * Wraps the texts that would run past the printed page and shrink the whole
 * print, or under a chart. A text alone in its row takes the empty cells to its
 * right, up to the page edge or the chart. A text with other cells in its row
 * stays in its own column, so a list keeps its columns.
 */
function wrapLongTexts(sheet: SheetSpec, named: ReadonlyMap<string, CellStyle>, sizes: SheetSizes, fontPt: number, maxPx: number): void {
  const pageCol = lastColumnWithin(sizes, maxPx);
  const cellsInRow = new Map<number, number>();
  for (const c of sheet.cells) {
    const { row } = parseCellRef(c.ref)!;
    cellsInRow.set(row, (cellsInRow.get(row) ?? 0) + 1);
  }
  const blocks = [...(sheet.merges ?? []), ...(sheet.autofilter ? [sheet.autofilter] : []), ...(sheet.sparklines ?? []).map((s) => s.at)].map((r) => parseRangeRef(r)!);
  blocks.push(...(sheet.tables ?? []).map(tableRange));
  const merged = new Set((sheet.merges ?? []).map((m) => formatCellRef(parseRangeRef(m)!.start)));
  const charts = (sheet.charts ?? []).map((c) => chartBox(c, standardSize(c), sizes));

  for (const c of sheet.cells) {
    if (typeof c.value !== "string" || !c.value.trim() || c.formula) continue;
    const at = parseCellRef(c.ref)!;
    const ref = formatCellRef(at);
    const style = resolveStyle(c.role, c.style, named);
    const pt = style.fontSize ?? fontPt;
    if (style.wrap || (style.align && style.align !== "left") || pt >= TITLE_PT) continue;
    if (sizes.wrap.has(ref) || merged.has(ref) || sizes.hidden.has(at.col) || at.col > pageCol) continue;
    const alone = cellsInRow.get(at.row) === 1 && !blocks.some((b) => at.row >= b.start.row && at.row <= b.end.row);
    const beside = alone ? charts.filter((b) => b.start.col > at.col && at.row >= b.start.row && at.row <= b.end.row) : [];
    const endCol = Math.min(pageCol, ...beside.map((b) => b.start.col - 1));
    const indent = style.indent ?? 0;
    const need = labelWidth(c.value, pt, Boolean(style.bold), fontPt);
    const overrun = beside.length || sheet.print?.fitWidth === false ? 1 : PAGE_OVERRUN;
    if (need + indent <= freeWidth(sizes, at.col, endCol) * overrun) continue;
    const last = alone ? endCol : at.col;
    sizes.wrap.set(ref, linesWithin(c.value, need, freeWidth(sizes, at.col, last) - indent));
    if (last > at.col) sizes.spans.set(ref, last);
  }
}

/** The last column (0-based) that ends within `maxPx` of the sheet's left edge. */
function lastColumnWithin(sizes: SheetSizes, maxPx: number): number {
  let col = 0;
  for (let px = colPx(sizes, 0); col < 16_383 && (px += colPx(sizes, col + 1)) <= maxPx; ) col++;
  return col;
}

/** Width in character units of the visible columns `from` to `to`. */
function freeWidth(sizes: SheetSizes, from: number, to: number): number {
  return span(from, to - from + 1, (c) => (sizes.hidden.has(c) ? 0 : (sizes.widths.get(c) ?? 8.43)));
}

/** Lines a text takes in `free` character units when it needs `need` (more than `free`) on one line. */
function linesWithin(text: string, need: number, free: number): number {
  return Math.max(2, wrapLines(text, Math.max(1, Math.floor((free - 1) / ((need - 1) / text.length)))));
}

/**
 * Rows where a wrapped text has other cells beside it. Those cells would stand at
 * the bottom edge, beside the last line. Left as they are: rows of column headers,
 * rows with a vertical alignment of their own other than top, and a wrapped label
 * followed by figures only, which read on from its last line as in a statement.
 */
function topRows(sheet: SheetSpec, named: ReadonlyMap<string, CellStyle>, sizes: SheetSizes, fontPt: number): Set<number> {
  const merges = mergesByStart(sheet);
  const rows = new Map<number, SheetSpec["cells"]>();
  for (const c of sheet.cells) {
    const at = parseCellRef(c.ref)!;
    const merge = merges.get(formatCellRef(at));
    if (!isFilled(c) || (merge && merge.end.row > merge.start.row)) continue;
    rows.set(at.row, [...(rows.get(at.row) ?? []), c]);
  }
  const tables = (sheet.tables ?? []).map(tableRange);
  const out = new Set<number>();
  for (const [row, cells] of rows) {
    const wraps = (c: SheetSpec["cells"][number]) => cellLines(c, resolveStyle(c.role, c.style, named), sizes.widths, sizes.wrap, merges, fontPt) > 1;
    if (!cells.some(wraps)) continue;
    if (cells.filter((c) => c.role === "header").length > 1 || tables.some((t) => t.start.row === row)) continue;
    if (cells.some((c) => (resolveStyle(c.role, c.style, named).valign ?? "top") !== "top")) continue;
    const [first, ...rest] = [...cells].sort((a, b) => parseCellRef(a.ref)!.col - parseCellRef(b.ref)!.col);
    const inTable = tables.some((t) => row > t.start.row && row <= t.end.row);
    const figures = rest.every((c) => c.formula || typeof c.value === "number");
    if (inTable || !(wraps(first!) && figures)) out.add(row);
  }
  return out;
}

const isFilled = (c: SheetSpec["cells"][number]): boolean => Boolean(c.formula) || (c.value !== undefined && c.value !== null && c.value !== "");

const mergesByStart = (sheet: SheetSpec): Map<string, RangeAddress> =>
  new Map((sheet.merges ?? []).map((m) => parseRangeRef(m)!).map((r) => [formatCellRef(r.start), r]));

/** Lines the text of a cell takes: wrapped by the compiler (`wrapped`) or by its own style. */
function cellLines(
  c: SheetSpec["cells"][number],
  style: CellStyle,
  widths: ReadonlyMap<number, number>,
  wrapped: ReadonlyMap<string, number>,
  merges: ReadonlyMap<string, RangeAddress>,
  fontPt: number,
): number {
  const at = parseCellRef(c.ref)!;
  const ref = formatCellRef(at);
  const lines = wrapped.get(ref) ?? 1;
  if (!style.wrap || typeof c.value !== "string") return lines;
  let width = 0;
  for (let col = at.col; col <= (merges.get(ref)?.end.col ?? at.col); col++) width += widths.get(col) ?? 8.43;
  const perChar = (labelWidth(c.value, style.fontSize ?? fontPt, Boolean(style.bold), fontPt) - 1) / Math.max(1, c.value.length);
  return Math.max(lines, wrapLines(c.value, Math.max(1, Math.floor((width - 1 - (style.indent ?? 0)) / perChar))));
}

function tableRange(t: TableSpec): RangeAddress {
  const start = parseCellRef(t.at)!;
  const rows = Math.max(t.rows.length, 1) + (t.totalsRow ? 1 : 0);
  return { start, end: { row: start.row + rows, col: start.col + t.columns.length - 1 } };
}

/**
 * Height in points the text of each row in `rows` needs. Excel stops fitting a
 * row to its text once the row has a height, so a given height is raised to this.
 */
function textHeights(
  sheet: SheetSpec,
  named: ReadonlyMap<string, CellStyle>,
  widths: ReadonlyMap<number, number>,
  wrapped: ReadonlyMap<string, number>,
  fontPt: number,
  rows: ReadonlyMap<number, number>,
): Map<number, number> {
  const need = new Map<number, number>();
  const raise = (row: number, height: number) => need.set(row, Math.max(need.get(row) ?? 0, height));
  const line = (defaultRowPx(fontPt) * 3) / 4;
  const merges = mergesByStart(sheet);
  for (const t of sheet.tables ?? []) {
    const { row } = parseCellRef(t.at)!;
    const last = row + Math.max(t.rows.length, 1) + (t.totalsRow ? 1 : 0);
    for (const r of rows.keys()) if (r >= row && r <= last) raise(r, line);
  }
  for (const c of sheet.cells) {
    const at = parseCellRef(c.ref)!;
    if (!rows.has(at.row) || !isFilled(c)) continue;
    const merge = merges.get(formatCellRef(at));
    if (merge && merge.end.row > merge.start.row) continue;
    const style = resolveStyle(c.role, c.style, named);
    const pt = style.fontSize ?? fontPt;
    const lines = cellLines(c, style, widths, wrapped, merges, fontPt);
    raise(at.row, lines > 1 ? headerRowHeight(lines, pt) : pt === fontPt ? line : (defaultRowPx(pt) * 3) / 4);
  }
  return need;
}

export interface ChartSize {
  width: number;
  height: number;
}

/** Below this share of its standard width or height a chart is no longer made smaller to clear the cells beside it. */
const MIN_CHART_FIT = 0.7;
/** Rounding between points and pixels: a chart this far into a cell does not cover it. */
const EDGE_PX = 2;

const standardSize = (chart: WorkbookChartSpec): ChartSize => ({
  width: (chart.widthCols ?? 8) * DEFAULT_COL_PX,
  height: (chart.heightRows ?? 15) * DEFAULT_ROW_PX,
});

const colPx = (sizes: SheetSizes, col: number) => {
  if (sizes.hidden.has(col)) return 0;
  const width = sizes.widths.get(col);
  return width === undefined ? DEFAULT_COL_PX : columnPx(width);
};

function span(from: number, count: number, px: (i: number) => number): number {
  let total = 0;
  for (let i = from; i < from + count; i++) total += px(i);
  return total;
}

/** The last row or column a length of `size` pixels reaches from the start of `from`. */
function reach(from: number, size: number, px: (i: number) => number, limit: number): number {
  let left = size - EDGE_PX;
  let i = from;
  while (i < limit && (left -= px(i)) > 0) i++;
  return i;
}

function chartBox(chart: WorkbookChartSpec, size: ChartSize, sizes: SheetSizes): RangeAddress {
  const start = parseCellRef(chart.anchor)!;
  return {
    start,
    end: {
      row: reach(start.row, size.height, (r) => rowPx(sizes, r), 1_048_575),
      col: reach(start.col, size.width, (c) => colPx(sizes, c), 16_383),
    },
  };
}

/** The tables and filled cells of a sheet. */
function contentRanges(sheet: SheetSpec): RangeAddress[] {
  const out = (sheet.tables ?? []).map(tableRange);
  for (const c of sheet.cells) {
    const at = parseCellRef(c.ref)!;
    if (c.formula || (c.value !== undefined && c.value !== null && c.value !== "")) out.push({ start: at, end: at });
  }
  return out;
}

/**
 * Pixel size and covered cells of every chart of the sheet. `widthCols` and
 * `heightRows` count standard 64 x 20 px cells. Where the sheet's own cells are
 * smaller, that size can run over filled cells or another chart past the
 * chart's columns and rows; the chart then ends at those columns or rows, unless
 * that would make it too small (the review reports the overlap instead).
 */
export function placeCharts(sheet: SheetSpec, sizes: SheetSizes): { size: ChartSize; box: RangeAddress }[] {
  const charts = sheet.charts ?? [];
  if (!charts.length) return [];
  const content = contentRanges(sheet);
  const standard = charts.map((c) => chartBox(c, standardSize(c), sizes));
  return charts.map((chart, i) => {
    const full = standardSize(chart);
    const at = standard[i]!.start;
    const obstacles = [...content, ...standard.filter((_, k) => k !== i)];
    const width = Math.min(full.width, span(at.col, chart.widthCols ?? 8, (c) => colPx(sizes, c)));
    const height = Math.min(full.height, span(at.row, chart.heightRows ?? 15, (r) => rowPx(sizes, r)));
    const options = [full, { ...full, height }, { ...full, width }, { width, height }].filter(
      (s) => s.width >= full.width * MIN_CHART_FIT && s.height >= full.height * MIN_CHART_FIT,
    );
    const clear = options.find((s) => {
      const box = chartBox(chart, s, sizes);
      return !obstacles.some((o) => visiblyOverlap(o, box, sizes.hidden));
    });
    const size = clear ?? full;
    return { size, box: chartBox(chart, size, sizes) };
  });
}

/** The last row (0-based) any cell, table (with its totals row) or merge uses; -1 for an empty sheet. */
export function lastUsedRow(sheet: SheetSpec): number {
  let last = -1;
  for (const c of sheet.cells) last = Math.max(last, parseCellRef(c.ref)!.row);
  for (const t of sheet.tables ?? []) last = Math.max(last, parseCellRef(t.at)!.row + Math.max(t.rows.length, 1) + (t.totalsRow ? 1 : 0));
  for (const m of sheet.merges ?? []) last = Math.max(last, parseRangeRef(m)!.end.row);
  return last;
}

/** More lines than this beside a chart read as a column of text: the notes go below the chart instead. */
const MAX_NOTE_LINES = 4;

export interface PlacedNote {
  text: string;
  /** 0-based row. */
  row: number;
  /** Lines the note wraps onto; 1 when it runs on one line. */
  lines: number;
  /** Last column (0-based) a wrapped note spans. */
  endCol: number;
}

/**
 * Where the sheet's notes go: one free row under everything the sheet holds.
 * A note that would run under a chart wraps over the columns left of it; when
 * those are too narrow, all notes go below that chart. A note longer than
 * `maxPx` wraps too, so it does not make the whole print smaller. `at` is the
 * first note row: a chart anchored at or below it moves down to make room.
 */
export function placeNotes(sheet: SheetSpec, sizes: SheetSizes, charts: readonly RangeAddress[], notePt: number, fontPt: number, maxPx: number): { at: number; notes: PlacedNote[] } {
  const texts = sheet.notes ?? [];
  if (!texts.length) return { at: Number.POSITIVE_INFINITY, notes: [] };
  const pageCol = lastColumnWithin(sizes, maxPx);
  let at = lastUsedRow(sheet) + 2;
  for (;;) {
    let below = at;
    const notes = texts.map((text, k): PlacedNote => {
      const row = at + k;
      const beside = charts.filter((c) => c.start.row < at && c.end.row >= row);
      const endCol = Math.min(pageCol, ...beside.map((c) => c.start.col - 1));
      const oneLine = { text, row, lines: 1, endCol: 0 };
      const free = freeWidth(sizes, 0, endCol);
      const need = labelWidth(text, notePt, false, fontPt);
      if (need <= free) return oneLine;
      const lines = linesWithin(text, need, free);
      if (beside.length && (free <= 1 || lines > MAX_NOTE_LINES)) below = Math.max(below, ...beside.map((c) => c.end.row + 2));
      return { text, row, lines, endCol };
    });
    if (below === at) return { at, notes: notes.filter((n) => n.row < 1_048_576) };
    at = below;
  }
}

/** Filled rows directly above a chart, up to this many, are its heading and stay with it. */
const MAX_HEADING_ROWS = 2;

/**
 * Rows (0-based) that must start a new printed page, so that no page edge cuts a
 * chart that fits on one page. The break goes above the chart's heading, and above
 * the charts and the table beside it when they fit on the new page too.
 */
export function chartPageBreaks(
  sheet: SheetSpec,
  named: ReadonlyMap<string, CellStyle>,
  sizes: SheetSizes,
  fontPt: number,
  charts: readonly { row: number; height: number }[],
  pagePx: number,
): number[] {
  if (!charts.length) return [];
  const tables = (sheet.tables ?? []).map(tableRange);
  const inTable = (row: number) => tables.some((t) => row >= t.start.row && row <= t.end.row);
  const filled = new Map(sheet.cells.filter(isFilled).map((c) => [parseCellRef(c.ref)!.row, 0]));
  const text = textHeights(sheet, named, sizes.widths, sizes.wrap, fontPt, filled);
  const px = (row: number) => (sizes.heights.has(row) ? rowPx(sizes, row) : Math.max(sizes.rowPx, Math.round(((text.get(row) ?? 0) * 4) / 3)));
  const lastRow = Math.max(...charts.map((c) => c.row));
  const tops = [0];
  for (let r = 0; r <= lastRow; r++) tops.push(tops[r]! + px(r));
  const bottom = (c: { row: number; height: number }) => tops[c.row]! + c.height;
  if (Math.max(...charts.map(bottom)) <= pagePx) return [];
  const repeated = span(0, sheet.print?.repeatRows ?? 0, px);
  // The program's own page edge can differ from this estimate by a little.
  const slack = sizes.rowPx;

  const breaks: number[] = [];
  for (let start = 0; start <= lastRow; ) {
    const edge = tops[start]! + pagePx - (start > 0 ? repeated : 0);
    let next = start + 1;
    while (next <= lastRow && tops[next + 1]! <= edge) next++;
    const room = pagePx - repeated - slack;
    const cut = charts.filter((c) => c.row > start && c.row < next && bottom(c) > edge - slack && c.height <= room).sort((a, b) => a.row - b.row)[0];
    if (!cut) {
      start = next;
      continue;
    }
    const allowed = (row: number) => row > start && bottom(cut) - tops[row]! <= room;
    const crossed = (row: number) => charts.filter((c) => c.row < row && bottom(c) > tops[row]! + EDGE_PX).map((c) => c.row);
    let at = cut.row;
    for (let above = crossed(at); above.length; above = crossed(at)) at = Math.min(...above);
    if (!allowed(at)) at = cut.row;
    const table = tables.find((t) => t.start.row < at && t.end.row >= at && t.end.row < next);
    if (table && allowed(table.start.row) && !crossed(table.start.row).length) at = table.start.row;
    let heading = at;
    while (heading > 0 && filled.has(heading - 1) && !inTable(heading - 1)) heading--;
    if (at - heading <= MAX_HEADING_ROWS && allowed(heading) && !crossed(heading).length) at = heading;
    breaks.push(at);
    start = at;
  }
  return breaks;
}

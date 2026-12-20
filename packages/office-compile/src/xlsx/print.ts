import { columnToIndex, parseCellRef, type SheetSpec } from "@vatsonai/office-spec";

// Print layout per sheet. Without it a sheet a little wider than the paper
// prints its last column alone on a second page and cuts charts in half
// (seen in the scorecard renders). Policy: the locale's paper (A4 outside the
// US/Canada), landscape when the used width does not fit portrait (unless the
// spec pins `landscape: false`), and always fit to one page wide (any number
// of pages tall) while shrinking stays readable. The width here is an
// estimate in the default font: a larger or wider workbook font (Arial 11)
// prints wider than estimated, so a sheet estimated at 903 px of 921 still
// lost its last column to page 2. Fit-to-width never enlarges, so a sheet
// that fits prints at 100 %.

/** Default engine column width (8.43 chars) in pixels. */
export const DEFAULT_COL_PX = 64;

/** OOXML paper size codes. */
const PAPER_LETTER = 1;
const PAPER_A4 = 9;

/** Printable width in pixels (96 dpi) with the engine's 0.7" side margins. */
const PRINTABLE_PX = {
  [PAPER_A4]: { portrait: Math.floor((8.27 - 1.4) * 96), landscape: Math.floor((11.69 - 1.4) * 96) },
  [PAPER_LETTER]: { portrait: Math.floor((8.5 - 1.4) * 96), landscape: Math.floor((11 - 1.4) * 96) },
} as const;

/** Below half size text is unreadable: wider sheets span pages instead of shrinking. */
const MIN_FIT_SCALE = 0.5;

/** Excel column width (characters) to pixels, as Excel rounds it for the default font. */
export function columnPx(width: number): number {
  return width < 1 ? Math.round(width * 12) : Math.trunc(width * 7 + 5);
}

export function paperFor(locale: string): number {
  return /-(US|CA)$/i.test(locale) ? PAPER_LETTER : PAPER_A4;
}

/** Rightmost pixel any cell, table or chart of the sheet reaches. */
export function usedWidthPx(sheet: SheetSpec, widths: ReadonlyMap<number, number>): number {
  const hidden = new Set((sheet.columns ?? []).filter((c) => c.hidden).map((c) => columnToIndex(c.col.toUpperCase())));
  const px = (col: number) => (hidden.has(col) ? 0 : widths.has(col) ? columnPx(widths.get(col)!) : DEFAULT_COL_PX);
  const left = (col: number) => {
    let x = 0;
    for (let c = 0; c < col; c++) x += px(c);
    return x;
  };
  let lastCol = -1;
  for (const cell of sheet.cells) {
    const at = parseCellRef(cell.ref);
    if (at) lastCol = Math.max(lastCol, at.col);
  }
  for (const m of sheet.merges ?? []) {
    const end = parseCellRef(m.split(":")[1] ?? "");
    if (end) lastCol = Math.max(lastCol, end.col);
  }
  for (const t of sheet.tables ?? []) {
    const at = parseCellRef(t.at);
    if (at) lastCol = Math.max(lastCol, at.col + t.columns.length - 1);
  }
  let right = lastCol >= 0 ? left(lastCol + 1) : 0;
  for (const chart of sheet.charts ?? []) {
    const at = parseCellRef(chart.anchor);
    if (at) right = Math.max(right, left(at.col) + (chart.widthCols ?? 8) * DEFAULT_COL_PX);
  }
  return right;
}

/** Default row height in pixels (15 pt). */
export const DEFAULT_ROW_PX = 20;
/** Printable height in inches lost to the engine's 0.75" top and bottom margins. */
const MARGIN_HEIGHT_IN = 1.5;
/** A sheet up to this share taller than a page, its notes not counted, is fitted onto it, instead of printing a near-empty second page. */
const FIT_PAGE_OVERFLOW = 1.35;
/** Fitting onto one page may shrink to this scale, no further. */
const MIN_PAGE_SCALE = 0.7;

/** Row heights of a sheet: points for the rows that differ (0-based), pixels for the rest. */
export interface RowSizes {
  heights: ReadonlyMap<number, number>;
  rowPx: number;
}

const STANDARD_ROWS: RowSizes = { heights: new Map(), rowPx: DEFAULT_ROW_PX };

export function rowPx(sizes: RowSizes, row: number): number {
  const pt = sizes.heights.get(row);
  return pt === undefined ? sizes.rowPx : Math.round((pt * 4) / 3);
}

/** Rows the sheet's notes take. */
export interface NoteRows {
  /** Last note row (0-based). */
  last: number;
  /** A chart anchored at or below this row (0-based) moves down by `shift` rows. */
  at: number;
  shift: number;
}

/** Lowest pixel any cell, table, chart or note of the sheet reaches. */
export function usedHeightPx(sheet: SheetSpec, sizes: RowSizes = STANDARD_ROWS, notes?: NoteRows): number {
  const top = (row: number) => {
    let y = row * sizes.rowPx;
    for (const r of sizes.heights.keys()) if (r < row) y += rowPx(sizes, r) - sizes.rowPx;
    return y;
  };
  let lastRow = -1;
  for (const cell of sheet.cells) {
    const at = parseCellRef(cell.ref);
    if (at) lastRow = Math.max(lastRow, at.row);
  }
  for (const t of sheet.tables ?? []) {
    const at = parseCellRef(t.at);
    if (at) lastRow = Math.max(lastRow, at.row + Math.max(t.rows.length, 1) + (t.totalsRow ? 1 : 0));
  }
  if (notes) lastRow = Math.max(lastRow, notes.last);
  let bottom = top(lastRow + 1);
  for (const chart of sheet.charts ?? []) {
    const at = parseCellRef(chart.anchor);
    if (at) bottom = Math.max(bottom, top(at.row + (notes && at.row >= notes.at ? notes.shift : 0)) + (chart.heightRows ?? 15) * DEFAULT_ROW_PX);
  }
  return bottom;
}

export interface PrintLayout {
  paper: number;
  landscape: boolean;
  /** Fit to one page wide (any number of pages tall); false only when that would shrink below half size. */
  fitWidth: boolean;
  /** Fit to one page: the sheet is a little taller than a page, so a second page would hold only its last rows. */
  fitPage: boolean;
  usedPx: number;
  /** Height of the sheet that one printed page holds, in sheet pixels. */
  pagePx: number;
}

function planPrintWidth(sheet: SheetSpec, widths: ReadonlyMap<number, number>, locale: string) {
  const paper = sheet.print?.paper ? (sheet.print.paper === "A4" ? PAPER_A4 : PAPER_LETTER) : paperFor(locale);
  const page = PRINTABLE_PX[paper as keyof typeof PRINTABLE_PX];
  const usedPx = usedWidthPx(sheet, widths);
  const landscape = sheet.print?.landscape ?? sheet.landscape ?? usedPx > page.portrait;
  const pageWidth = landscape ? page.landscape : page.portrait;
  const fitWidth = sheet.print?.fitWidth ?? (usedPx === 0 || pageWidth / usedPx >= MIN_FIT_SCALE);
  return { paper, landscape, fitWidth, usedPx, pageWidth };
}

/** Widest a line of text may run, in pixels, before it makes the print smaller or adds a page beside it. */
export function printedWidthPx(sheet: SheetSpec, widths: ReadonlyMap<number, number>, locale: string): number {
  const { fitWidth, usedPx, pageWidth } = planPrintWidth(sheet, widths, locale);
  return fitWidth ? Math.max(usedPx, pageWidth) : pageWidth;
}

export function planPrintLayout(sheet: SheetSpec, widths: ReadonlyMap<number, number>, locale: string, rows?: RowSizes, notes?: NoteRows): PrintLayout {
  const { paper, landscape, fitWidth, usedPx, pageWidth } = planPrintWidth(sheet, widths, locale);
  const inches = paper === PAPER_A4 ? { w: 8.27, h: 11.69 } : { w: 8.5, h: 11 };
  const pageHeight = Math.floor(((landscape ? inches.w : inches.h) - MARGIN_HEIGHT_IN) * 96);
  const contentH = usedHeightPx(sheet, rows);
  const usedH = notes ? usedHeightPx(sheet, rows, notes) : contentH;
  const scale = Math.min(usedPx > 0 ? pageWidth / usedPx : 1, pageHeight / Math.max(usedH, 1), 1);
  const fitPage = sheet.print?.fitWidth !== false && usedH > pageHeight && contentH <= pageHeight * FIT_PAGE_OVERFLOW && scale >= MIN_PAGE_SCALE;
  const widthScale = fitWidth && usedPx > 0 ? Math.min(pageWidth / usedPx, 1) : 1;
  return { paper, landscape, fitWidth, fitPage, usedPx, pagePx: pageHeight / widthScale };
}

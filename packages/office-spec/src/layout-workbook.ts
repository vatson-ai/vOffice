import { type CellAddress, formatCellRef, parseCellRef, parseQualifiedRange, parseRangeRef, quoteSheetName } from "./refs";
import type { CellSpec, SheetSpec, WorkbookSpec } from "./workbook";

// Layout defaults a finished workbook has, applied to the parsed spec so the
// compiler, the formula evaluation and the returned spec agree:
// - the header row sits directly above the block it labels (a month header
//   in row 1 over a calculation that starts in row 11 moves down to row 10);
// - month headers carry the year when the title names one ("Jan" -> "Jan 2027");
// - the first sheet starts with a title row (the workbook title), unless its
//   first row already is one or the sheet says `title: false`.
// Moving cells rewrites every reference to them: cell refs, formulas on every
// sheet, tables, merges, conditional formats, validations, charts and names.
// When a reference cannot be rewritten safely (INDIRECT, whole-row or
// whole-column ranges, a range the move would tear apart), the sheet is left
// exactly as the model wrote it.

/** Style of the title cell the layout writes. */
export const SHEET_TITLE_STYLE = { bold: true, fontSize: 14 } as const;

type Remap = (a: CellAddress) => CellAddress;

class Unsafe extends Error {}

const SHEET_PREFIX = String.raw`(?:'((?:[^']|'')+)'|([A-Za-z_À-ɏ][A-Za-z0-9_.À-ɏ]*))!`;
const A1 = String.raw`\$?[A-Za-z]{1,3}\$?\d{1,7}`;
const REF = new RegExp(String.raw`(?<![A-Za-z0-9_.À-ɏ$])(?:${SHEET_PREFIX})?(${A1}(?::${A1})?)(?![A-Za-z0-9_(À-ɏ])`, "g");
/** Whole rows (3:5) or whole columns (B:D): a move cannot rewrite them safely. */
const ROW_OR_COL_RANGE = /(?<![A-Za-z0-9_.$])\$?(?:\d+:\$?\d+|[A-Za-z]{1,3}:\$?[A-Za-z]{1,3})(?![A-Za-z0-9_(])/;

/** One A1 cell token with its `$` marks kept. */
function mapCellToken(token: string, map: Remap): string {
  const m = /^(\$?)([A-Za-z]{1,3})(\$?)(\d+)$/.exec(token)!;
  const at = parseCellRef(`${m[2]}${m[4]}`)!;
  const to = map(at);
  // A move past the last row or column cannot be written: leave the sheet as it is.
  if (to.row < 0 || to.col < 0 || to.row >= 1_048_576 || to.col >= 16_384) throw new Unsafe(token);
  const ref = formatCellRef(to);
  const col = /^[A-Z]+/.exec(ref)![0];
  return `${m[1]}${col}${m[3]}${to.row + 1}`;
}

/** A range token (`B2:C9` or `B2`), moved as a whole; throws when the move would change its shape. */
function mapRangeToken(token: string, map: Remap): string {
  const parts = token.split(":");
  const range = parseRangeRef(token.replaceAll("$", ""));
  if (!range) throw new Unsafe(token);
  if (parts.length === 2) {
    const corners: CellAddress[] = [range.start, range.end, { row: range.start.row, col: range.end.col }, { row: range.end.row, col: range.start.col }];
    const moved = corners.map(map);
    const dr = moved[0].row - range.start.row;
    const dc = moved[0].col - range.start.col;
    if (moved.some((m, i) => m.row - corners[i].row !== dr || m.col - corners[i].col !== dc)) throw new Unsafe(token);
    // Every row of the range must move by the same amount, not only its corners.
    for (let r = range.start.row; r <= range.end.row; r++) {
      const m = map({ row: r, col: range.start.col });
      if (m.row - r !== dr || m.col - range.start.col !== dc) throw new Unsafe(token);
    }
    return parts.map((p) => mapCellToken(p, map)).join(":");
  }
  return mapCellToken(token, map);
}

/**
 * Rewrites the references in `formula` that point at sheet `target`
 * (unqualified ones count as `own`). String literals and structured
 * references stay as they are.
 */
export function remapFormula(formula: string, own: string, target: string, map: Remap, rename?: string): string {
  const pieces = formula.split(/("(?:[^"]|"")*"|\[[^\]]*\]+)/);
  return pieces
    .map((piece, i) => {
      if (i % 2 === 1) return piece;
      if (/\bINDIRECT\s*\(/i.test(piece) || ROW_OR_COL_RANGE.test(piece.replace(new RegExp(SHEET_PREFIX, "g"), ""))) throw new Unsafe(piece);
      return piece.replace(REF, (whole, quoted: string | undefined, bare: string | undefined, range: string) => {
        const sheet = quoted ? quoted.replaceAll("''", "'") : (bare ?? own);
        if (sheet.toLowerCase() !== target.toLowerCase()) return whole;
        const prefix = rename === undefined ? whole.slice(0, whole.length - range.length) : rename.toLowerCase() === own.toLowerCase() ? "" : `${quoteSheetName(rename)}!`;
        return prefix + mapRangeToken(range, map);
      });
    })
    .join("");
}

/** A range as written in a spec field, optionally sheet-qualified, on `own` sheet unless qualified. */
function remapQualified(ref: string, own: string, target: string, map: Remap, rename?: string): string {
  const bang = ref.lastIndexOf("!");
  const sheetPart = bang >= 0 ? ref.slice(0, bang) : undefined;
  const sheet = sheetPart === undefined ? own : sheetPart.startsWith("'") ? sheetPart.slice(1, -1).replaceAll("''", "'") : sheetPart;
  if (sheet.toLowerCase() !== target.toLowerCase()) return ref;
  const body = ref.slice(bang + 1);
  if (rename !== undefined) return `${quoteSheetName(rename)}!${mapRangeToken(body, map)}`;
  return `${sheetPart === undefined ? "" : `${sheetPart}!`}${mapRangeToken(body, map)}`;
}

/** Row heights follow the row's filled cells: a header row can move away from empty cells beside it. */
function remapRows(sheet: SheetSpec, map: Remap): NonNullable<SheetSpec["rows"]> {
  const cells = rowsOf(sheet);
  return sheet.rows!.map((r) => {
    const cell = cells.get(r.row - 1)?.find(filled);
    const to = map({ row: r.row - 1, col: cell ? parseCellRef(cell.ref)!.col : 0 }).row;
    if (to < 0 || to >= 1_048_576) throw new Unsafe(`row ${r.row}`);
    return { ...r, row: to + 1 };
  });
}

/**
 * Moves cells on sheet `target` by `map` and rewrites every reference to them
 * in the workbook. Returns null (nothing changed) when a reference cannot be
 * rewritten safely.
 */
export function remapSheet(spec: WorkbookSpec, target: string, map: Remap, rename?: string): WorkbookSpec | null {
  try {
    const sheets = spec.sheets.map((sheet) => {
      const own = sheet.name;
      const f = (formula: string) => remapFormula(formula, own, target, map, rename);
      const q = (ref: string) => remapQualified(ref, own, target, map, rename);
      const here = own.toLowerCase() === target.toLowerCase();
      const next: SheetSpec = {
        ...sheet,
        cells: sheet.cells.map((c) => ({
          ...c,
          ...(here ? { ref: mapCellToken(c.ref, map) } : {}),
          ...(c.formula ? { formula: f(c.formula) } : {}),
        })),
      };
      if (sheet.tables) {
        next.tables = sheet.tables.map((t) => {
          const width = t.columns.length - 1;
          const height = Math.max(t.rows.length, 1) + (t.totalsRow ? 1 : 0);
          const at = parseCellRef(t.at)!;
          const end = formatCellRef({ row: at.row + height, col: at.col + width });
          const moved = here ? mapRangeToken(`${t.at.replaceAll("$", "")}:${end}`, map).split(":")[0] : t.at;
          return { ...t, at: moved, rows: t.rows.map((r) => r.map((c) => (c && typeof c === "object" ? { formula: f(c.formula) } : c))) };
        });
      }
      if (here && sheet.rows) next.rows = remapRows(sheet, map);
      if (sheet.merges) next.merges = sheet.merges.map(q);
      if (sheet.conditionalFormats) {
        next.conditionalFormats = sheet.conditionalFormats.map((cf) => ({
          ...cf,
          range: q(cf.range),
          rule: cf.rule.type === "formula" ? { ...cf.rule, formula: f(cf.rule.formula) } : cf.rule,
        }));
      }
      // A list source may be a defined name, which is not a range to move.
      if (sheet.validations) next.validations = sheet.validations.map((v) => ({ ...v, range: q(v.range), ...(v.source && parseQualifiedRange(v.source) ? { source: q(v.source) } : {}) }));
      if (sheet.autofilter && here) next.autofilter = mapRangeToken(sheet.autofilter.replaceAll("$", ""), map);
      if (sheet.sparklines) next.sparklines = sheet.sparklines.map((sl) => ({ ...sl, ...(here ? { at: mapCellToken(sl.at, map) } : {}), range: q(sl.range) }));
      if (here && sheet.print?.repeatRows) next.print = { ...sheet.print, repeatRows: map({ row: sheet.print.repeatRows - 1, col: 0 }).row + 1 };
      if (sheet.charts) {
        next.charts = sheet.charts.map((c) => ({
          ...c,
          ...(here ? { anchor: mapCellToken(c.anchor, map) } : {}),
          ...(c.categories ? { categories: q(c.categories) } : {}),
          series: c.series.map((s) => ({ ...s, values: q(s.values) })),
        }));
      }
      if (here && sheet.freeze && sheet.freeze.rows > 0) {
        next.freeze = { ...sheet.freeze, rows: map({ row: sheet.freeze.rows - 1, col: 0 }).row + 1 };
      }
      return next;
    });
    const names = spec.names?.map((n) => ({ ...n, ref: remapQualified(n.ref, "\u0000", target, map, rename) }));
    return { ...spec, sheets, ...(names ? { names } : {}) };
  } catch (e) {
    if (e instanceof Unsafe) return null;
    throw e;
  }
}

// ---------------------------------------------------------------------------

const filled = (c: CellSpec) => Boolean(c.formula) || (c.value !== undefined && c.value !== null && c.value !== "");
const isFigure = (c: CellSpec) => Boolean(c.formula) || typeof c.value === "number";

function rowsOf(sheet: SheetSpec): Map<number, CellSpec[]> {
  const rows = new Map<number, CellSpec[]>();
  for (const c of sheet.cells) {
    const at = parseCellRef(c.ref);
    if (!at) continue;
    rows.set(at.row, [...(rows.get(at.row) ?? []), c]);
  }
  return rows;
}

/** Rows a table covers, header to totals. */
function tableRows(sheet: SheetSpec): Set<number> {
  const out = new Set<number>();
  for (const t of sheet.tables ?? []) {
    const at = parseCellRef(t.at);
    if (!at) continue;
    const height = 1 + Math.max(t.rows.length, 1) + (t.totalsRow ? 1 : 0);
    for (let r = at.row; r < at.row + height; r++) out.add(r);
  }
  return out;
}

/**
 * A header row (three or more text cells, no figures, at least one marked
 * `header` or styled bold) whose columns get their figures only several rows
 * further down moves to the row just above those figures, when that row is
 * free in the header's columns. Its empty cells are dropped.
 */
export function attachHeaderRows(spec: WorkbookSpec, sheetIndex: number): WorkbookSpec {
  const sheet = spec.sheets[sheetIndex];
  const named = new Map((spec.styles ?? []).map((s) => [s.id, s]));
  const bold = (c: CellSpec) => c.role === "header" || (typeof c.style === "string" ? named.get(c.style)?.bold : c.style?.bold) === true;
  const rows = rowsOf(sheet);
  const inTables = tableRows(sheet);
  for (const [r, cells] of [...rows].sort((a, b) => a[0] - b[0])) {
    const texts = cells.filter((c) => typeof c.value === "string" && c.value !== "");
    if (texts.length < 3 || cells.some(isFigure) || !texts.some(bold) || inTables.has(r)) continue;
    const cols = texts.map((c) => parseCellRef(c.ref)!.col);
    const dataCols = cols.filter((c) => c !== Math.min(...cols));
    // First row below with figures under at least half of the header's columns.
    let data = -1;
    for (const [r2, below] of [...rows].filter(([r2]) => r2 > r).sort((a, b) => a[0] - b[0])) {
      const under = below.filter((c) => isFigure(c) && dataCols.includes(parseCellRef(c.ref)!.col)).length;
      if (under * 2 >= dataCols.length) {
        data = r2;
        break;
      }
    }
    if (data <= r + 1) continue;
    const to = data - 1;
    const taken = new Set((rows.get(to) ?? []).filter(filled).map((c) => parseCellRef(c.ref)!.col));
    if (inTables.has(to) || cols.some((c) => taken.has(c))) continue;
    // Empty cells of the header row stay behind (dropped), so they cannot collide.
    const moving = new Set(texts.map((c) => c.ref.replaceAll("$", "").toUpperCase()));
    const trimmed: WorkbookSpec = {
      ...spec,
      sheets: spec.sheets.map((s, i) =>
        i === sheetIndex ? { ...s, cells: s.cells.filter((c) => parseCellRef(c.ref)!.row !== r || moving.has(c.ref.replaceAll("$", "").toUpperCase())) } : s,
      ),
    };
    const moved = remapSheet(trimmed, sheet.name, (a) => (a.row === r && cols.includes(a.col) ? { row: to, col: a.col } : a));
    if (!moved) return spec;
    // A pane frozen through the header row stays frozen through it.
    const freeze = sheet.freeze;
    if (freeze && freeze.rows === r + 1) {
      return { ...moved, sheets: moved.sheets.map((s, i) => (i === sheetIndex ? { ...s, freeze: { ...freeze, rows: to + 1 } } : s)) };
    }
    return moved;
  }
  return spec;
}

const MONTHS_EN = ["january", "february", "march", "april", "may", "june", "july", "august", "september", "october", "november", "december"];

/** Month index (0-11) of a bare month name in English or the workbook's language, else -1. */
function monthIndex(text: string, locale: string): number {
  const t = text.trim().toLowerCase().replace(/\.$/, "");
  if (t.length < 3) return -1;
  for (let m = 0; m < 12; m++) {
    const names = [MONTHS_EN[m], MONTHS_EN[m].slice(0, 3)];
    if (m === 8) names.push("sept");
    try {
      for (const month of ["long", "short"] as const) {
        names.push(new Intl.DateTimeFormat(locale, { month, timeZone: "UTC" }).format(new Date(Date.UTC(2001, m, 15))).toLowerCase().replace(/\.$/, ""));
      }
    } catch {
      // Unknown locale: English names only.
    }
    if (names.includes(t)) return m;
  }
  return -1;
}

/**
 * Bare month names in a row ("Jan", "Feb", ...: two or more) get the year when
 * the sheet's or workbook's title names exactly one ("Jan-Jun 2027"), or two
 * consecutive ones the months run across ("Jul 2027 - Jun 2028").
 */
export function monthHeadersWithYear(spec: WorkbookSpec, sheetIndex: number): WorkbookSpec {
  const sheet = spec.sheets[sheetIndex];
  const title = [typeof sheet.title === "string" ? sheet.title : "", spec.title ?? "", sheet.name].join(" ");
  const years = [...new Set([...title.matchAll(/\b(19|20)\d{2}\b/g)].map((m) => Number(m[0])))].sort();
  if (years.length === 0 || years.length > 2 || (years.length === 2 && years[1] !== years[0] + 1)) return spec;
  const change = new Map<string, string>();
  for (const cells of rowsOf(sheet).values()) {
    const months = cells
      .map((c) => ({ c, m: typeof c.value === "string" ? monthIndex(c.value, spec.locale) : -1 }))
      .filter((x) => x.m >= 0)
      .sort((a, b) => parseCellRef(a.c.ref)!.col - parseCellRef(b.c.ref)!.col);
    if (months.length < 2) continue;
    let year = years[0];
    let wraps = 0;
    months.forEach((x, i) => {
      if (i > 0 && x.m < months[i - 1].m) {
        wraps++;
        year++;
      }
      change.set(x.c.ref, `${String(x.c.value).trim()} ${year}`);
    });
    if (wraps !== years.length - 1) return spec;
  }
  if (change.size === 0) return spec;
  return {
    ...spec,
    sheets: spec.sheets.map((s, i) => (i === sheetIndex ? { ...s, cells: s.cells.map((c) => (change.has(c.ref) ? { ...c, value: change.get(c.ref)! } : c)) } : s)),
  };
}

/** A lone text in A1 that reads as a title: the title's own words, or set large (12 pt and up). */
function isTitleCell(spec: WorkbookSpec, cell: CellSpec, title: string): boolean {
  if (typeof cell.value !== "string" || parseCellRef(cell.ref)!.col !== 0) return false;
  if (cell.value.trim() === title.trim()) return true;
  const style = typeof cell.style === "string" ? spec.styles?.find((s) => s.id === cell.style) : cell.style;
  return (style?.fontSize ?? 0) >= 12;
}

/**
 * A title row: the sheet's `title`, or the workbook title on the first sheet.
 * A first row that already holds one lone text is taken as the title. The
 * title goes in A1 with a free row under it; the sheet moves down as far as
 * that needs.
 */
export function addTitleRow(spec: WorkbookSpec, sheetIndex: number): WorkbookSpec {
  const sheet = spec.sheets[sheetIndex];
  if (sheet.title === false) return spec;
  const title = sheet.title ?? (sheetIndex === 0 ? spec.title : undefined);
  if (!title) return spec;
  const rows = rowsOf(sheet);
  const occupied = (r: number) => (rows.get(r) ?? []).some(filled) || tableRows(sheet).has(r) || (sheet.merges ?? []).some((m) => parseRangeRef(m)?.start.row === r);
  const first = (rows.get(0) ?? []).filter(filled);
  if (first.length === 1 && isTitleCell(spec, first[0], title)) return spec;
  const chartsAtTop = (sheet.charts ?? []).some((c) => parseCellRef(c.anchor)!.row <= 1);
  const free = chartsAtTop ? 0 : !occupied(0) ? (!occupied(1) ? 2 : 1) : 0;
  const shift = 2 - free;
  let next: WorkbookSpec | null = spec;
  if (shift > 0) next = remapSheet(spec, sheet.name, (a) => ({ row: a.row + shift, col: a.col }));
  if (!next) return spec;
  const cell: CellSpec = { ref: "A1", value: title, style: { ...SHEET_TITLE_STYLE } };
  return { ...next, sheets: next.sheets.map((s, i) => (i === sheetIndex ? { ...s, cells: [...s.cells, cell] } : s)) };
}

/** Cells (sheet, row, col) every formula, name and chart of the workbook reads, with the sheet that reads them. */
function readers(spec: WorkbookSpec): { from: string; sheet: string; range: { start: CellAddress; end: CellAddress } }[] {
  const out: { from: string; sheet: string; range: { start: CellAddress; end: CellAddress } }[] = [];
  const names = new Map((spec.names ?? []).map((n) => [n.name.toLowerCase(), n.ref]));
  // `seen` stops a name whose ref spells its own name (Sales -> '🙂 sales'!X57) from recursing for ever.
  const collect = (formula: string, own: string, seen = new Set<string>()) => {
    const code = formula.replace(/"(?:[^"]|"")*"/g, '""');
    for (const m of code.matchAll(REF)) {
      const range = parseRangeRef(m[3].replaceAll("$", ""));
      if (range) out.push({ from: own, sheet: (m[1] ? m[1].replaceAll("''", "'") : (m[2] ?? own)).toLowerCase(), range });
    }
    for (const m of code.matchAll(/[A-Za-z_À-ɏ][A-Za-z0-9_.À-ɏ]*/g)) {
      const key = m[0].toLowerCase();
      const ref = names.get(key);
      if (ref && !seen.has(key)) collect(ref, own, new Set(seen).add(key));
    }
  };
  for (const sheet of spec.sheets) {
    for (const c of sheet.cells) if (c.formula) collect(c.formula, sheet.name);
    for (const t of sheet.tables ?? []) for (const r of t.rows) for (const c of r) if (c && typeof c === "object") collect(c.formula, sheet.name);
    for (const ch of sheet.charts ?? []) for (const ref of [ch.categories, ...ch.series.map((x) => x.values)]) if (ref) collect(ref, sheet.name);
  }
  return out;
}

const isInputRow = (cells: CellSpec[]) =>
  cells.some((c) => c.role === "input" && !c.formula) && cells.filter(filled).every((c) => !c.formula && (c.role === "input" || c.role === "label" || c.role === "note" || typeof c.value === "string"));

/**
 * Inputs placed below the calculation that reads them (a threshold under the
 * totals) move above it: the input rows go to the top of that calculation's
 * block (its header row), with a free row under them; the block moves down.
 * Needs a free row above the inputs, so the move is a clean exchange of rows.
 */
export function inputsFirst(spec: WorkbookSpec, sheetIndex: number): WorkbookSpec {
  const sheet = spec.sheets[sheetIndex];
  if (sheet.tables?.length) return spec;
  const rows = rowsOf(sheet);
  const sorted = [...rows.keys()].sort((a, b) => a - b);
  const reads = readers(spec).filter((r) => r.sheet === sheet.name.toLowerCase());
  // The last block of input rows on the sheet.
  const inputRows = sorted.filter((r) => isInputRow(rows.get(r)!));
  if (inputRows.length === 0) return spec;
  const b = inputRows[inputRows.length - 1];
  let a = b;
  while (inputRows.includes(a - 1)) a--;
  if (sorted.some((r) => r > b && (rows.get(r) ?? []).some(filled))) return spec;
  if ((rows.get(a - 1) ?? []).some(filled) || a < 2) return spec;
  // Formula rows on this sheet that read the block; all must sit above it.
  const readerRows = new Set<number>();
  for (const cell of sheet.cells) {
    if (!cell.formula) continue;
    const own = readers({ ...spec, sheets: [{ ...sheet, cells: [cell], charts: [], tables: [] }] }).filter((r) => r.sheet === sheet.name.toLowerCase());
    if (own.some((r) => r.range.start.row <= b && r.range.end.row >= a)) readerRows.add(parseCellRef(cell.ref)!.row);
  }
  if (readerRows.size === 0 || [...readerRows].some((r) => r > a) || !reads.length) return spec;
  // Top of the calculation block: up from its first formula row through filled rows, stopping under a title.
  let top = Math.min(...readerRows);
  while (top - 1 >= 0 && (rows.get(top - 1) ?? []).some(filled) && (rows.get(top - 1) ?? []).filter(filled).length > 1) top--;
  if (top >= a) return spec;
  const h = b - a + 1;
  const map: Remap = ({ row, col }) => {
    if (row >= a && row <= b) return { row: top + (row - a), col };
    if (row === a - 1) return { row: top + h, col };
    if (row >= top && row < a - 1) return { row: row + h + 1, col };
    return { row, col };
  };
  return remapSheet(spec, sheet.name, map) ?? spec;
}

/** Most rows and columns an inputs-only sheet may have to be folded into the sheet that reads it. */
const SMALL_INPUT_SHEET = { rows: 15, cols: 3 } as const;

/**
 * A small sheet of inputs only (labels and input values, no formulas, tables
 * or charts) that one other sheet reads prints alone on a near-empty page.
 * It moves to the top of that sheet, which moves down; every reference to it
 * follows and the sheet goes.
 */
export function mergeInputSheets(spec: WorkbookSpec): WorkbookSpec {
  if (spec.sheets.length < 2) return spec;
  for (const [si, sheet] of spec.sheets.entries()) {
    if (si === 0 || sheet.tables?.length || sheet.charts?.length || sheet.merges?.length || sheet.conditionalFormats?.length || sheet.validations?.length) continue;
    const used = sheet.cells.filter(filled);
    if (used.length === 0 || !used.some((c) => c.role === "input")) continue;
    if (!used.every((c) => !c.formula && (c.role === "input" || c.role === "label" || c.role === "note" || typeof c.value === "string"))) continue;
    const at = used.map((c) => parseCellRef(c.ref)!);
    const first = Math.min(...at.map((x) => x.row));
    const h = Math.max(...at.map((x) => x.row)) - first + 1;
    if (h > SMALL_INPUT_SHEET.rows || Math.max(...at.map((x) => x.col)) >= SMALL_INPUT_SHEET.cols) continue;
    const from = new Set(readers(spec).filter((r) => r.sheet === sheet.name.toLowerCase()).map((r) => r.from.toLowerCase()));
    if (from.size !== 1 || from.has(sheet.name.toLowerCase())) continue;
    const mi = spec.sheets.findIndex((s) => from.has(s.name.toLowerCase()));
    const main = spec.sheets[mi];
    // Room at the top of the main sheet: its cells move down by the block and a free row.
    const shifted = remapSheet(spec, main.name, (a) => ({ row: a.row + h + 1, col: a.col }));
    if (!shifted) continue;
    const merged = remapSheet(shifted, sheet.name, (a) => ({ row: a.row - first, col: a.col }), main.name);
    if (!merged) continue;
    const moved = merged.sheets[si];
    const rows = [...(moved.rows ?? []).filter((r) => r.row >= 1 && r.row <= h), ...(merged.sheets[mi].rows ?? [])];
    const sheets = merged.sheets
      .map((s, i) => (i === mi ? { ...s, cells: [...moved.cells, ...s.cells], ...(rows.length ? { rows } : {}) } : s))
      .filter((_, i) => i !== si);
    return mergeInputSheets({ ...merged, sheets });
  }
  return spec;
}

/** The layout defaults above, sheet by sheet. Pure; returns the spec unchanged when nothing applies. */
export function layoutWorkbookSpec(spec: WorkbookSpec): WorkbookSpec {
  let out = mergeInputSheets(spec);
  out.sheets.forEach((_, i) => {
    out = inputsFirst(out, i);
    out = attachHeaderRows(out, i);
    out = monthHeadersWithYear(out, i);
    out = addTitleRow(out, i);
  });
  return out;
}

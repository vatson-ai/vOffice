import { isoDateSerial } from "@vatsonai/office-spec";
import { EditError, matchText, nearest } from "../errors";
import { formatRef, numToCol, parseRef, rewriteFormula, type CellPos } from "../refs";
import { applySplices, attr, decodeXml, escapeText, inner, kid, kids, parseXml, path, startTag, withAttr, type Splice, type XmlNode } from "../xml";
import { type Book, cellXml, keptCellAttrs, rowNumber, type CellInput, type SheetInfo } from "./book";
import { Styles, stylesPart, type StylePatch } from "./styles";

// Cell writes: find the cell by ref or by header and row label, write its
// value, formula and style as one splice in the sheet XML.

/** How many rows down a header row may sit. */
const HEADER_SCAN_ROWS = 60;

export function needSheet(book: Book, name: string): SheetInfo {
  const s = book.sheet(name);
  if (!s) throw new EditError(`No sheet named "${name}"`, nearest(name, book.sheets().map((x) => x.name)));
  return s;
}

/** The row number for a row label (text in a cell of a label column) or a number. */
export function findRow(book: Book, sheet: SheetInfo, row: string | number, opts: { leftOf?: number; below?: number } = {}): number {
  if (typeof row === "number") return row;
  const cells = book.cells(sheet).filter((c) => !c.formula && c.text.trim() !== "" && !/^-?[\d.,]+$/.test(c.text));
  const pool = cells.filter((c) => {
    const p = parseRef(c.ref)!;
    return (opts.leftOf === undefined || p.col < opts.leftOf) && (opts.below === undefined || p.row > opts.below);
  });
  const search = pool.length ? pool : cells;
  const hits = matchText(row, search.map((c) => c.text));
  if (hits.length === 0) throw new EditError(`No row labelled "${row}" in sheet "${sheet.name}"`, nearest(row, search.map((c) => c.text)));
  const rows = [...new Set(hits.map((i) => parseRef(search[i]!.ref)!.row))];
  if (rows.length > 1) throw new EditError(`Row label "${row}" matches rows ${rows.join(", ")} in sheet "${sheet.name}"; give the row number`, hits.map((i) => `${search[i]!.ref}: ${search[i]!.text}`));
  return rows[0]!;
}

/** The cell for an op: `ref`, or `column` (header text) with `row` (label or number). */
export function resolveCell(book: Book, sheet: SheetInfo, t: { ref?: string; column?: string; row?: string | number }): CellPos {
  if (t.ref) return parseRef(t.ref)!;
  if (!t.column || t.row === undefined) throw new EditError("Give ref, or column with row");
  const cells = book.cells(sheet).filter((c) => !c.formula && c.text.trim() !== "" && parseRef(c.ref)!.row <= HEADER_SCAN_ROWS);
  const hits = matchText(t.column, cells.map((c) => c.text));
  if (hits.length === 0) throw new EditError(`No column header "${t.column}" in sheet "${sheet.name}"`, nearest(t.column, cells.map((c) => c.text)));
  // The first header row that holds it.
  const header = parseRef(cells[hits[0]!]!.ref)!;
  const row = findRow(book, sheet, t.row, { leftOf: header.col, below: header.row });
  return { col: header.col, row };
}

/** XML element name with the prefix the sheet uses (`row` or `x:row`). */
export function named(prefixOf: XmlNode, local: string): string {
  const i = prefixOf.name.indexOf(":");
  return i >= 0 ? `${prefixOf.name.slice(0, i)}:${local}` : local;
}

export interface CellWrite {
  value?: CellInput;
  formula?: string;
  style?: StylePatch;
  /** Write the formula as an array formula of this one cell, with the `cm` attribute of a dynamic one. */
  array?: { cm?: string };
}

export interface CellWriteResult {
  ref: string;
  before: string;
  after: string;
}

/** Writes one cell. Returns the text before and after for the change summary. */
export function writeCell(book: Book, sheet: SheetInfo, pos: CellPos, w: CellWrite): CellWriteResult {
  const ref = formatRef(pos);
  const formula = w.formula?.replace(/^=/, "");
  let value = w.value;
  // A value is always written as data, even when it starts with "=", so text from a mail or a file never runs as a formula.
  // A "|" inside a string or a quoted sheet name ('Q1|Q2'!A1) is fine; one outside them links to another program.
  if (formula?.replace(/"(?:[^"]|"")*"/g, '""').replace(/'(?:[^']|'')*'/g, "''").includes("|")) {
    throw new EditError(`${formatRef(pos)}: the formula links to another program (a "|" outside quotes); write the value or a formula without "|"`);
  }
  unshareAt(book, sheet, pos);
  let xml = book.pkg.need(sheet.part);
  let root = parseXml(xml);
  const ws = path(root, "worksheet")!;
  let data = kid(ws, "sheetData");
  if (!data) throw new EditError(`Sheet "${sheet.name}" has no cell data`);
  if (data.selfClosing) {
    xml = xml.slice(0, data.start) + `<${data.name}></${data.name}>` + xml.slice(data.end);
    root = parseXml(xml);
    data = kid(path(root, "worksheet")!, "sheetData")!;
  }
  const rows = kids(data, "row");
  const row = rows.find((r) => rowNumber(xml, r) === pos.row);
  const existing = row ? kids(row, "c").find((c) => parseRef(attr(xml, c, "r") ?? "")?.col === pos.col) : undefined;
  const before = existing ? book.readCell(xml, existing) : undefined;

  // Style: keep the cell's, else the row's or the column's default.
  let style = existing ? attr(xml, existing, "s") : undefined;
  if (style === undefined && row && attr(xml, row, "customFormat") === "1") style = attr(xml, row, "s");
  if (style === undefined) style = columnStyle(xml, ws, pos.col);
  const styles = (() => {
    const part = stylesPart(book.pkg, book.workbookPart);
    return part ? new Styles(book.pkg, part) : undefined;
  })();
  let patch = w.style;
  // A date text becomes a date serial with a date format, unless the cell already shows dates.
  if (typeof value === "string" && /^\d{4}-\d{2}-\d{2}$/.test(value)) {
    const serial = isoDateSerial(value);
    if (serial !== null) {
      value = serial;
      if (!patch?.numberFormat && styles && !styles.isDate(Number(style ?? 0))) patch = { ...patch, numberFormat: "yyyy-mm-dd" };
    }
  }
  if (patch && Object.keys(patch).length) {
    if (!styles) throw new EditError("The workbook has no styles part, so a style cannot be set");
    style = String(styles.patch(Number(style ?? 0), patch));
  }

  // Keep the existing value when only the style changes.
  let cell: string;
  if (value === undefined && formula === undefined && existing) {
    const tag = withAttr(startTag(xml, existing), "s", style && style !== "0" ? style : undefined);
    cell = tag + (existing.selfClosing ? "" : xml.slice(existing.openEnd, existing.end));
    if (existing.selfClosing && !tag.endsWith("/>")) cell = tag.replace(/>$/, "/>");
  } else {
    const old = existing && kid(existing, "f");
    const wasArray = old && attr(xml, old, "t") === "array";
    let keep = existing ? keptCellAttrs(startTag(xml, existing)) : "";
    // `cm` marks a dynamic array formula, so it goes with the formula.
    if (wasArray) keep = withAttr(`<c${keep}>`, "cm", undefined).slice(2, -1);
    if (w.array?.cm) keep += ` cm="${w.array.cm}"`;
    cell = cellXml(ref, style, value ?? null, book, formula, keep);
    if (w.array) cell = cell.replace("<f>", `<f t="array" ref="${ref}">`);
    // Reread: addString may have changed nothing in this part, but keep offsets honest.
  }
  if (named(data, "c") !== "c") cell = cell.replace(/<(\/?)(c|f|v|is|t)\b/g, `<$1${named(data, "$2")}`);

  const splices: Splice[] = [];
  if (existing) splices.push({ start: existing.start, end: existing.end, text: cell });
  else if (row) {
    const cells = kids(row, "c");
    const next = cells.find((c) => (parseRef(attr(xml, c, "r") ?? "")?.col ?? 0) > pos.col);
    if (row.selfClosing) {
      const tag = startTag(xml, row).replace(/\s*\/>$/, ">");
      splices.push({ start: row.start, end: row.end, text: `${fixSpans(tag, pos.col)}${cell}</${row.name}>` });
    } else {
      splices.push({ start: row.start, end: row.openEnd, text: fixSpans(startTag(xml, row), pos.col) });
      splices.push({ start: next ? next.start : row.closeStart, end: next ? next.start : row.closeStart, text: cell });
    }
  } else {
    const next = rows.find((r) => rowNumber(xml, r) > pos.row);
    const at = next ? next.start : data.closeStart;
    splices.push({ start: at, end: at, text: `<${named(data, "row")} r="${pos.row}">${cell}</${named(data, "row")}>` });
  }
  const dim = kid(ws, "dimension");
  if (dim) splices.push({ start: dim.start, end: dim.end, text: grownDimension(xml, dim, pos) });
  book.pkg.write(sheet.part, applySplices(xml, splices));
  const afterText = formula !== undefined ? `=${formula}` : value === null || value === undefined ? (before?.text ?? "") : String(w.value);
  return { ref, before: before ? (before.formula !== undefined ? `=${before.formula}` : before.text) : "", after: afterText };
}

export function fixSpans(tag: string, col: number): string {
  const m = /\bspans="(\d+):(\d+)"/.exec(tag);
  if (!m) return tag;
  const a = Math.min(Number(m[1]), col);
  const b = Math.max(Number(m[2]), col);
  return tag.replace(m[0], `spans="${a}:${b}"`);
}

export function grownDimension(xml: string, dim: XmlNode, first: CellPos, last = first): string {
  const tag = startTag(xml, dim);
  const ref = attr(xml, dim, "ref") ?? "A1";
  const [a, b] = ref.split(":");
  const p = parseRef(a!) ?? first;
  const q = parseRef(b ?? a!) ?? last;
  const lo = { col: Math.min(p.col, q.col, first.col), row: Math.min(p.row, q.row, first.row) };
  const hi = { col: Math.max(p.col, q.col, last.col), row: Math.max(p.row, q.row, last.row) };
  const next = lo.col === hi.col && lo.row === hi.row ? formatRef(lo) : `${formatRef(lo)}:${formatRef(hi)}`;
  return withAttr(tag, "ref", next) + (dim.selfClosing ? "" : xml.slice(dim.openEnd, dim.end));
}

export function columnStyle(xml: string, ws: XmlNode, col: number): string | undefined {
  const cols = kid(ws, "cols");
  if (!cols) return undefined;
  for (const c of kids(cols, "col")) {
    const min = Number(attr(xml, c, "min"));
    const max = Number(attr(xml, c, "max"));
    if (col >= min && col <= max) return attr(xml, c, "style");
  }
  return undefined;
}

// Formula results ----------------------------------------------------------------

/** A cell whose value comes from a formula. */
export interface ResultCell {
  c: XmlNode;
  ref: string;
  /** The formula of the cell, absent when a formula in another cell fills it. */
  f?: XmlNode;
  /** The array formula or data table that fills the cell together with others. */
  block?: ResultBlock;
}

export interface ResultBlock {
  /** The cell that holds the formula. */
  ref: string;
  /** The `cm` attribute of that cell. */
  cm?: string;
  range: string;
  kind: "array formula" | "data table";
  /** Excel decides how many cells it fills. */
  dynamic: boolean;
  f: XmlNode;
  from: CellPos;
  to: CellPos;
}

/** The cells of a sheet that show a formula result, also those that an array formula or a data table fills. */
export function resultCells(xml: string): ResultCell[] {
  const data = path(parseXml(xml), "worksheet", "sheetData");
  const out: ResultCell[] = [];
  let open: ResultBlock[] = [];
  for (const row of data ? kids(data, "row") : []) {
    if (open.length) open = open.filter((b) => b.to.row >= rowNumber(xml, row));
    for (const c of kids(row, "c")) {
      const f = kid(c, "f");
      if (!f && !open.length) continue;
      const ref = attr(xml, c, "r") ?? "";
      const pos = parseRef(ref);
      if (f) {
        const own = blockOf(xml, c, f, ref);
        if (own) open.push(own);
        out.push({ c, ref, f, ...(own ? { block: own } : {}) });
        continue;
      }
      const block = pos && open.find((b) => pos.row >= b.from.row && pos.row <= b.to.row && pos.col >= b.from.col && pos.col <= b.to.col);
      if (block) out.push({ c, ref, block });
    }
  }
  return out;
}

function blockOf(xml: string, c: XmlNode, f: XmlNode, ref: string): ResultBlock | undefined {
  const t = attr(xml, f, "t");
  if (t !== "array" && t !== "dataTable") return undefined;
  const range = attr(xml, f, "ref") ?? ref;
  const [a = "", b = a] = range.split(":");
  const from = parseRef(a);
  const to = parseRef(b);
  if (!from || !to) return undefined;
  const cm = attr(xml, c, "cm");
  return { ref, ...(cm ? { cm } : {}), range, kind: t === "array" ? "array formula" : "data table", dynamic: t === "array" && cm !== undefined, f, from, to };
}

// Shared formulas --------------------------------------------------------------

/** Moves a formula by an offset the way a fill does: relative parts move, `$` parts stay. */
export function translateFormula(formula: string, dRow: number, dCol: number): string {
  if (dRow === 0 && dCol === 0) return formula;
  return rewriteFormula(formula, ({ range }) => ({
    range: range.replace(/(\$?)([A-Za-z]{1,3})?(\$?)(\d+)?/g, (all, cAbs: string, col: string | undefined, rAbs: string, row: string | undefined) => {
      if (!all || (!col && !row)) return all;
      let out = "";
      if (col) out += cAbs ? `$${col}` : numToCol(Math.max(1, colNum(col) + dCol));
      else out += cAbs;
      if (row) out += rAbs ? `$${row}` : String(Math.max(1, Number(row) + dRow));
      else out += rAbs;
      return out;
    }),
  }));
}

function colNum(c: string): number {
  let n = 0;
  for (const ch of c.toUpperCase()) n = n * 26 + ch.charCodeAt(0) - 64;
  return n;
}

/** Shared-formula groups of a sheet: si -> master formula and cells. */
function sharedGroups(xml: string): Map<string, { master?: { pos: CellPos; formula: string }; cells: { c: XmlNode; f: XmlNode; pos: CellPos }[] }> {
  const root = parseXml(xml);
  const data = path(root, "worksheet", "sheetData");
  const groups = new Map<string, { master?: { pos: CellPos; formula: string }; cells: { c: XmlNode; f: XmlNode; pos: CellPos }[] }>();
  if (!data) return groups;
  for (const row of kids(data, "row"))
    for (const c of kids(row, "c")) {
      const f = kid(c, "f");
      if (!f || attr(xml, f, "t") !== "shared") continue;
      const si = attr(xml, f, "si") ?? "";
      const pos = parseRef(attr(xml, c, "r") ?? "")!;
      const g = groups.get(si) ?? { cells: [] };
      if (attr(xml, f, "ref") !== undefined && !f.selfClosing) g.master = { pos, formula: decodeXml(inner(xml, f)) };
      g.cells.push({ c, f, pos });
      groups.set(si, g);
    }
  return groups;
}

/** Writes every member of the selected shared-formula groups as its own formula. */
export function unshare(book: Book, sheet: SheetInfo, pick: (masterFormula: string, si: string) => boolean): number {
  const xml = book.pkg.need(sheet.part);
  if (!xml.includes('t="shared"')) return 0;
  const splices: Splice[] = [];
  let n = 0;
  for (const [si, g] of sharedGroups(xml)) {
    if (!g.master || !pick(g.master.formula, si)) continue;
    for (const { f, pos } of g.cells) {
      const text = translateFormula(g.master.formula, pos.row - g.master.pos.row, pos.col - g.master.pos.col);
      let tag = startTag(xml, f).replace(/\s*\/>$/, ">");
      for (const a of ["t", "ref", "si"]) tag = withAttr(tag, a, undefined);
      splices.push({ start: f.start, end: f.end, text: `${tag}${escapeText(text)}</${f.name}>` });
      n++;
    }
  }
  if (splices.length) book.pkg.write(sheet.part, applySplices(xml, splices));
  return n;
}

/** Before a cell is overwritten: when it is a shared-formula master, its group is written out. */
function unshareAt(book: Book, sheet: SheetInfo, pos: CellPos): void {
  const xml = book.pkg.need(sheet.part);
  if (!xml.includes('t="shared"')) return;
  const groups = sharedGroups(xml);
  const hit = [...groups.entries()].find(([, g]) => g.master && g.master.pos.row === pos.row && g.master.pos.col === pos.col);
  if (hit) unshare(book, sheet, (_, si) => si === hit[0]);
}

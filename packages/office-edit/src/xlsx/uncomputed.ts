import { colToNum, parseRef, rewriteFormula, splitSheetRef } from "../refs";
import { attr, decodeXml, descendants, inner, kids, parseXml, path } from "../xml";
import type { Book } from "./book";

// Finding the formulas whose LibreOffice result means nothing because it rests on a
// function LibreOffice does not have, also when IFERROR or COUNT hides the error.

/** A formula cell as LibreOffice saved it. */
export interface SavedFormula {
  sheet: string;
  ref: string;
  formula: string;
}

interface Area {
  sheet: string;
  top: number;
  bottom: number;
  left: number;
  right: number;
}

interface Reader {
  key: string;
  area: Area;
}

const TALL = 32;

export const cellKey = (sheet: string, ref: string): string => `${sheet.toLowerCase()}!${ref}`;

/** Formula text without strings, quoted sheet names and bracketed parts. */
const bare = (formula: string): string => formula.replace(/"[^"]*"|'[^']*'|\[[^[\]]*\]/g, " ");

const words = (text: string): string[] => text.match(/[\p{L}\p{N}_.]+\(?/gu) ?? [];

/** LibreOffice writes the functions it knows in capitals and any other in lower case. */
export function callsUnknown(formula: string): boolean {
  return words(bare(formula)).some((w) => {
    if (!w.endsWith("(")) return false;
    const name = w.replace(/^(?:_xlfn\.)?(?:_xlws\.)?/, "");
    // It knows GETPIVOTDATA, but has no pivot table that Excel made to read from.
    return name !== name.toUpperCase() || name === "GETPIVOTDATA(";
  });
}

function areaOf(sheet: string, range: string): Area | null {
  const [a = "", b = a] = range.replace(/\$/g, "").split(":");
  const from = /^([A-Za-z]*)(\d*)$/.exec(a);
  const to = /^([A-Za-z]*)(\d*)$/.exec(b);
  if (!from || !to) return null;
  const rows = [Number(from[2] || 1), Number(to[2] || Infinity)];
  const cols = [from[1] ? colToNum(from[1]) : 1, to[1] ? colToNum(to[1]) : Infinity];
  return { sheet: sheet.toLowerCase(), top: Math.min(...rows), bottom: Math.max(...rows), left: Math.min(...cols), right: Math.max(...cols) };
}

/** The cells that a formula names itself. */
function areasIn(formula: string, home: string | undefined): Area[] {
  const out: Area[] = [];
  rewriteFormula(formula, ({ sheet, range }) => {
    const at = sheet ?? home;
    const area = at === undefined ? null : areaOf(at, range);
    if (area) out.push(area);
    return { range };
  });
  return out;
}

/** The cells behind each defined name and table, by lower-case name. */
function namedAreas(book: Book): Map<string, Area[]> {
  const out = new Map<string, Area[]>();
  const add = (name: string, areas: Area[]) => out.set(name.toLowerCase(), [...(out.get(name.toLowerCase()) ?? []), ...areas]);
  const xml = book.workbookXml;
  const names = path(parseXml(xml), "workbook", "definedNames");
  for (const n of names ? kids(names, "definedName") : []) add(attr(xml, n, "name") ?? "", areasIn(decodeXml(inner(xml, n)), undefined));
  for (const s of book.sheets())
    for (const t of book.pkg.related(s.part, "table")) {
      const part = book.pkg.need(t.name);
      for (const table of descendants(parseXml(part), "table")) {
        const area = areaOf(s.name, splitSheetRef(attr(part, table, "ref") ?? "").range);
        if (area) add(attr(part, table, "displayName") ?? attr(part, table, "name") ?? "", [area]);
      }
    }
  return out;
}

/** The sheets that a formula reads, also through names and tables, in lower case. */
export function sheetsBehind(book: Book, formula: string): string[] {
  const named = namedAreas(book);
  const areas = [...areasIn(formula, undefined), ...words(bare(formula)).flatMap((w) => named.get(w.toLowerCase()) ?? [])];
  return [...new Set(areas.map((a) => a.sheet))];
}

/**
 * The formula cells that call a function LibreOffice does not have, that are in `failed`,
 * or that read such a cell directly or through other cells. Keys are from `cellKey`.
 */
export function restsOnUncomputed(book: Book, formulas: readonly SavedFormula[], failed: ReadonlySet<string>): Set<string> {
  const found = new Set(formulas.filter((f) => failed.has(cellKey(f.sheet, f.ref)) || callsUnknown(f.formula)).map((f) => cellKey(f.sheet, f.ref)));
  if (!found.size) return found;

  const named = namedAreas(book);
  // Short ranges are filed under each of their rows, so a large sheet stays fast; tall ones under the sheet.
  const readers = new Map<string, Reader[]>();
  const file = (at: string, r: Reader) => {
    const list = readers.get(at);
    if (list) list.push(r);
    else readers.set(at, [r]);
  };
  for (const f of formulas) {
    const key = cellKey(f.sheet, f.ref);
    if (found.has(key)) continue;
    for (const area of [...areasIn(f.formula, f.sheet), ...words(bare(f.formula)).flatMap((w) => named.get(w.toLowerCase()) ?? [])]) {
      if (area.bottom - area.top >= TALL) file(area.sheet, { key, area });
      else for (let row = area.top; row <= area.bottom; row++) file(`${area.sheet}!${row}`, { key, area });
    }
  }
  const queue = [...found];
  for (let at = queue.pop(); at !== undefined; at = queue.pop()) {
    const cut = at.lastIndexOf("!");
    const sheet = at.slice(0, cut);
    const pos = parseRef(at.slice(cut + 1));
    if (!pos) continue;
    for (const place of [`${sheet}!${pos.row}`, sheet]) {
      const list = readers.get(place) ?? [];
      const hit = list.filter(({ area }) => pos.row >= area.top && pos.row <= area.bottom && pos.col >= area.left && pos.col <= area.right);
      if (!hit.length) continue;
      for (const { key } of hit) {
        if (found.has(key)) continue;
        found.add(key);
        queue.push(key);
      }
      readers.set(place, list.filter((r) => !found.has(r.key)));
    }
  }
  return found;
}

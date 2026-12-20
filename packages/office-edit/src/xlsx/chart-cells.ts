import { rangeCells, splitSheetRef, type CellPos } from "../refs";
import { attr, decodeXml, inner, kids, parseXml, path } from "../xml";
import type { Book } from "./book";
import { sheetsBehind } from "./uncomputed";

// The cells that a chart reference reads: a range, a list of ranges, or a
// defined name that stands for one of these.

export interface ChartCells {
  /** The cells in the order of the chart points; null when only Excel can tell. */
  cells: { sheet: string; at: CellPos }[] | null;
  /** The sheets that the reference rests on, in lower case. */
  sheets: string[];
}

interface DefinedName {
  name: string;
  /** Index of the sheet that has the name for itself. */
  scope: number | undefined;
  text: string;
}

const MAX_CELLS = 10_000;
const MAX_DEPTH = 8;

/** Reads chart references of a workbook as it is now. */
export function chartCellReader(book: Book): (ref: string) => ChartCells {
  const sheets = book.sheets().map((s) => s.name.toLowerCase());
  const xml = book.workbookXml;
  const list = path(parseXml(xml), "workbook", "definedNames");
  const names: DefinedName[] = (list ? kids(list, "definedName") : []).map((n) => {
    const scope = attr(xml, n, "localSheetId");
    return { name: (attr(xml, n, "name") ?? "").toLowerCase(), scope: scope === undefined ? undefined : Number(scope), text: decodeXml(inner(xml, n)) };
  });

  const definition = (name: string, sheet: string | undefined): DefinedName | undefined => {
    const same = names.filter((n) => n.name === name.toLowerCase());
    const own = sheet === undefined ? undefined : same.find((n) => n.scope === sheets.indexOf(sheet));
    return own ?? same.find((n) => n.scope === undefined);
  };

  const read = (ref: string, depth: number): ChartCells => {
    const cells: { sheet: string; at: CellPos }[] = [];
    const found = new Set<string>();
    let known = true;
    for (const part of listParts(ref)) {
      const { sheet: prefix, range } = splitSheetRef(part);
      const sheet = prefix?.toLowerCase();
      // `[0]` is this workbook; any other number is a link to another one.
      if (sheet?.startsWith("[") && sheet !== "[0]") {
        known = false;
        continue;
      }
      const at = sheet !== undefined && sheets.includes(sheet) ? rangeCells(range, MAX_CELLS) : [];
      if (at.length) {
        found.add(sheet!);
        for (const pos of at) cells.push({ sheet: sheet!, at: pos });
        continue;
      }
      const name = depth < MAX_DEPTH ? definition(range, sheet) : undefined;
      const inName = name ? read(name.text, depth + 1) : undefined;
      if (inName?.cells) cells.push(...inName.cells);
      else known = false;
      for (const s of inName?.sheets ?? sheetsBehind(book, part)) found.add(s);
    }
    return { cells: known && cells.length ? cells : null, sheets: [...found] };
  };
  const done = new Map<string, ChartCells>();
  return (ref) => {
    const result = done.get(ref) ?? read(ref, 0);
    done.set(ref, result);
    return result;
  };
}

/** The parts of `(Data!$A$1,Data!$A$3)`; a reference without a list is its only part. */
function listParts(ref: string): string[] {
  const text = ref.trim();
  const list = text.startsWith("(") && text.endsWith(")") ? text.slice(1, -1) : text;
  const parts: string[] = [];
  let quoted = false;
  let depth = 0;
  let start = 0;
  for (let i = 0; i < list.length; i++) {
    const ch = list[i];
    if (ch === "'") quoted = !quoted;
    else if (quoted) continue;
    else if (ch === "(" || ch === "{") depth++;
    else if (ch === ")" || ch === "}") depth--;
    else if (ch === "," && depth === 0) {
      parts.push(list.slice(start, i));
      start = i + 1;
    }
  }
  parts.push(list.slice(start));
  return parts;
}

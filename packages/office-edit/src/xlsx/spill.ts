import { recalcWorkbook, type OfficeTools } from "@vatsonai/office-render";
import { OfficePackage } from "../package";
import { formatRef, numToCol, parseRef, type CellPos } from "../refs";
import { applySplices, attr, descendants, inner, kid, kids, parseXml, path, startTag, withAttr } from "../xml";
import { resultBlocks } from "./blocks";
import { Book, rowNumber, type SheetInfo } from "./book";
import { named, resultCells, type ResultBlock } from "./cells";

// LibreOffice keeps the saved range of a dynamic array. When the result gets smaller, it fills the
// spare cells with #N/A, or repeats a single value in them. When it gets larger, it drops the rest.
// Excel lays the array out again, unless something stands in the way.

const LAST_COL = 16384;
const LAST_ROW = 1048576;

interface Probe {
  sheet: SheetInfo;
  block: ResultBlock;
  at: string;
}

/**
 * Gives each dynamic array that `pick` accepts the size of its result and empties the cells it gives
 * back. Returns the sheets with a new layout. An array stays as it is when its size is an error, or
 * when it would grow over a cell in use.
 */
export async function fitDynamicArrays(book: Book, tools: OfficeTools, pick: (sheet: string, ref: string) => boolean): Promise<string[]> {
  const { bytes, probes } = withProbes(book, pick);
  if (!probes.length) return [];
  const result = new Book(new OfficePackage((await recalcWorkbook(bytes, { tools })).bytes));
  const changed: string[] = [];
  for (const sheet of book.sheets()) {
    const own = probes.filter((p) => p.sheet.part === sheet.part);
    const probed = own.length ? result.sheet(sheet.name) : undefined;
    if (!probed) continue;
    const sizes = new Map(result.cells(probed).map((c) => [c.ref, Number(c.text)]));
    const ends = new Map<string, CellPos>();
    for (const { block, at } of own) {
      const size = sizes.get(at);
      if (!size || !Number.isInteger(size)) continue;
      const to = {
        row: block.from.row + Math.floor(size / (LAST_COL + 1)) - 1,
        col: block.from.col + (size % (LAST_COL + 1)) - 1,
      };
      if (to.row === block.to.row && to.col === block.to.col) continue;
      if ((to.row > block.to.row || to.col > block.to.col) && !isFree(book, sheet, block, to)) continue;
      ends.set(block.ref, to);
    }
    if (!ends.size) continue;
    resizeBlocks(book, sheet, ends);
    changed.push(sheet.name);
  }
  return changed;
}

interface Area {
  from: CellPos;
  to: CellPos;
}

const meet = (a: Area, b: Area): boolean => a.from.row <= b.to.row && b.from.row <= a.to.row && a.from.col <= b.to.col && b.from.col <= a.to.col;

/** True when a block can grow to `to`: no value, formula, merged cell, table or other block is there. */
function isFree(book: Book, sheet: SheetInfo, block: ResultBlock, to: CellPos): boolean {
  if (to.row > LAST_ROW || to.col > LAST_COL) return false;
  const area = { from: block.from, to };
  const xml = book.pkg.need(sheet.part);
  const root = parseXml(xml);
  const merged = descendants(root, "mergeCell").map((m) => attr(xml, m, "ref"));
  const tables = book.pkg.related(sheet.part, "table").flatMap((t) => {
    const part = book.pkg.need(t.name);
    return descendants(parseXml(part), "table").map((n) => attr(part, n, "ref"));
  });
  for (const range of [...merged, ...tables]) {
    const [a = "", b = a] = (range ?? "").split(":");
    const [start, end] = [parseRef(a), parseRef(b)];
    if (start && end && meet(area, { from: start, to: end })) return false;
  }
  if (resultBlocks(xml).some((b) => b.ref !== block.ref && meet(area, b))) return false;
  return descendants(root, "c").every((c) => {
    const at = parseRef(attr(xml, c, "r") ?? "");
    if (!at || !meet(area, { from: at, to: at }) || meet(block, { from: at, to: at })) return true;
    return !kid(c, "v") && !kid(c, "is") && !kid(c, "f");
  });
}

/** A copy of the workbook with the size of each array in a row under the data, in the last columns. */
function withProbes(book: Book, pick: (sheet: string, ref: string) => boolean): { bytes: Uint8Array; probes: Probe[] } {
  const probes: Probe[] = [];
  const copy = new Book(new OfficePackage(book.pkg.save().bytes));
  for (const sheet of book.sheets()) {
    const xml = book.pkg.need(sheet.part);
    const blocks = resultBlocks(xml).filter((b) => b.dynamic && pick(sheet.name, b.ref));
    const data = blocks.length ? path(parseXml(xml), "worksheet", "sheetData") : undefined;
    if (!data) continue;
    const row = Math.max(...kids(data, "row").map((r) => rowNumber(xml, r)), ...blocks.map((b) => b.to.row)) + 1;
    if (!(row <= LAST_ROW)) continue;
    const [c, f] = [named(data, "c"), named(data, "f")];
    const cells = blocks.map((block, i) => {
      const at = `${numToCol(LAST_COL - blocks.length + 1 + i)}${row}`;
      probes.push({ sheet, block, at });
      const formula = inner(xml, block.f);
      return `<${c} r="${at}"><${f} t="array" ref="${at}">ROWS(${formula})*${LAST_COL + 1}+COLUMNS(${formula})</${f}></${c}>`;
    });
    const text = `<${named(data, "row")} r="${row}">${cells.join("")}</${named(data, "row")}>`;
    copy.pkg.write(sheet.part, applySplices(xml, [{ start: data.closeStart, end: data.closeStart, text }]));
  }
  return { bytes: copy.pkg.save().bytes, probes };
}

function resizeBlocks(book: Book, sheet: SheetInfo, ends: ReadonlyMap<string, CellPos>): void {
  const xml = book.pkg.need(sheet.part);
  const splices = resultCells(xml).flatMap(({ c, ref, f, block }) => {
    const to = block && ends.get(block.ref);
    if (!to) return [];
    if (f) {
      const end = formatRef(to);
      return [{ start: f.start, end: f.openEnd, text: withAttr(startTag(xml, f), "ref", end === ref ? ref : `${ref}:${end}`) }];
    }
    const pos = parseRef(ref)!;
    if (pos.row <= to.row && pos.col <= to.col) return [];
    if (!kid(c, "v") && !kid(c, "is")) return [];
    return [{ start: c.start, end: c.end, text: withAttr(startTag(xml, c), "t", undefined).replace(/\s*\/?>$/, "/>") }];
  });
  book.pkg.write(sheet.part, applySplices(xml, splices));
}

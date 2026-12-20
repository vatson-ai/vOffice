import { EditError } from "../errors";
import { formatRef, mapRow, parseRef, type CellPos, type RowOp } from "../refs";
import { applySplices, attr, startTag, withAttr } from "../xml";
import type { Book, SheetInfo } from "./book";
import { resultCells, type ResultBlock } from "./cells";

// Array formulas and data tables: one formula that fills a block of cells.
// Excel refuses an edit that cuts such a block, except for a dynamic array,
// which it lays out again. The same rules hold here.

/** The array formulas and data tables of a sheet. */
export function resultBlocks(xml: string): ResultBlock[] {
  if (!/\bt="(?:array|dataTable)"/.test(xml)) return [];
  return resultCells(xml).flatMap((r) => (r.f && r.block ? [r.block] : []));
}

export const isOneCell = (b: ResultBlock): boolean => b.from.row === b.to.row && b.from.col === b.to.col;

const holds = (b: ResultBlock, p: CellPos): boolean => p.row >= b.from.row && p.row <= b.to.row && p.col >= b.from.col && p.col <= b.to.col;

const size = (b: ResultBlock): number => (b.to.row - b.from.row + 1) * (b.to.col - b.from.col + 1);

/** Empties the cells that a block fills, apart from its first one and those in `skip`. */
function clearFilled(book: Book, sheet: SheetInfo, block: ResultBlock, skip: ReadonlySet<string> = new Set()): void {
  const xml = book.pkg.need(sheet.part);
  const splices = resultCells(xml)
    .filter((r) => !r.f && r.block?.ref === block.ref && !skip.has(r.ref))
    .map(({ c }) => ({ start: c.start, end: c.end, text: withAttr(startTag(xml, c), "t", undefined).replace(/\s*\/?>$/, "/>") }));
  if (splices.length) book.pkg.write(sheet.part, applySplices(xml, splices));
}

/** Before values or formulas go into cells: refuses a write that leaves a block half replaced. */
export function claimCells(book: Book, sheet: SheetInfo, cells: readonly CellPos[]): void {
  const written = new Set(cells.map(formatRef));
  for (const b of resultBlocks(book.pkg.need(sheet.part))) {
    if (isOneCell(b)) continue;
    const hits = cells.filter((p) => holds(b, p));
    if (!hits.length || new Set(hits.map(formatRef)).size === size(b)) continue;
    if (!written.has(b.ref)) {
      throw new EditError(
        `${formatRef(hits[0]!)} is filled by the ${b.kind} in ${b.ref} (${b.range}), so a value here would be lost; change the cells that the formula reads, or write to another cell`,
      );
    }
    if (!b.dynamic) throw new EditError(`${b.ref} holds the ${b.kind} that fills ${b.range}, so it cannot change alone; to replace it, ${replaceHint(b)}`);
    clearFilled(book, sheet, b, written);
  }
}

const replaceHint = (b: ResultBlock): string => `write a value or formula into every cell of ${b.range} with one set_range`;

/** Before a row op: refuses one that cuts a block, and empties a dynamic array whose formula goes. */
export function checkRowOp(book: Book, sheet: SheetInfo, op: RowOp): void {
  const last = op.at + op.count - 1;
  const rows = op.count === 1 ? `row ${op.at}` : `rows ${op.at} to ${last}`;
  for (const b of resultBlocks(book.pkg.need(sheet.part))) {
    if (op.kind === "delete" && op.at <= b.from.row && last >= b.to.row) continue;
    if (b.dynamic) {
      if (mapRow(b.from.row, op) === null) clearFilled(book, sheet, b);
      continue;
    }
    // A data table reads the row above it.
    const top = b.kind === "data table" ? b.from.row - 1 : b.from.row;
    const cuts = op.kind === "insert" ? op.at > top && op.at <= b.to.row : op.at <= b.to.row && last >= top;
    if (cuts) {
      const what = op.kind === "insert" ? `An insert at row ${op.at}` : `Deleting ${rows}`;
      const instead = op.kind === "insert" ? `insert above row ${top} or below row ${b.to.row}` : `delete rows ${top} to ${b.to.row} together`;
      throw new EditError(`${what} on '${sheet.name}' would cut the ${b.kind} in ${b.ref} (${b.range}); ${instead}, or first replace it: ${replaceHint(b)}`);
    }
    const xml = book.pkg.need(sheet.part);
    for (const a of b.kind === "data table" ? ["r1", "r2"] : []) {
      const input = parseRef(attr(xml, b.f, a) ?? "");
      if (input && mapRow(input.row, op) === null) {
        throw new EditError(`Deleting ${rows} on '${sheet.name}' would remove ${formatRef(input)}, the input cell of the data table in ${b.range}; keep that row, or delete the table too`);
      }
    }
  }
}

import type { OfficeTools } from "@vatsonai/office-render";
import { EditError } from "../errors";
import { OfficePackage } from "../package";
import { WorkbookEditPlanSchema, type WorkbookEditOp, type WorkbookEditPlanInput } from "../plan";
import { colToNum, formatRef, parseRef, type CellPos } from "../refs";
import { parsePlan, q, runOps, type EditOptions, type EditResult } from "../result";
import { ZipError } from "../zip";
import { Book } from "./book";
import { claimCells, isOneCell, resultBlocks } from "./blocks";
import { findRow, needSheet, resolveCell, translateFormula, writeCell } from "./cells";
import { dropCalcChain, lacksResults, recalc, refreshChartCaches, usesShownPrecision, type CellMove } from "./recalc";
import { applyRowOp, copyRowStyle } from "./rows";
import { sheetCharts, updateWorkbookChart } from "./charts";
import { addSheet, renameSheet } from "./sheets";
import { insertJoinsBlock, rangesEndingAbove } from "./totals";
import { deleteSheet, setColumnWidth, topLeft } from "./more";

export interface EditWorkbookOptions extends EditOptions {
  /** Override LibreOffice discovery (tests); null means not installed. */
  tools?: OfficeTools | null;
}

/** Applies a WorkbookEditPlan to an .xlsx; untouched parts stay byte-identical. */
export async function editWorkbook(bytes: Uint8Array, plan: WorkbookEditPlanInput | unknown, opts: EditWorkbookOptions = {}): Promise<EditResult> {
  const parsed = parsePlan(WorkbookEditPlanSchema, plan);
  if (!parsed.ok) return parsed;
  let pkg: OfficePackage;
  let book: Book;
  try {
    pkg = new OfficePackage(bytes);
    book = new Book(pkg);
    if (!book.sheets().length) throw new ZipError("No sheets");
  } catch (err) {
    return { ok: false, error: `Not a readable .xlsx file: ${(err as Error).message}`, candidates: [] };
  }
  const changes: string[] = [];
  const warnings: string[] = [];
  const refErrors = () => new Map(book.sheets().map((s) => [s.name, (pkg.need(s.part).match(/#REF!/g) ?? []).length]));
  const refsBefore = refErrors();
  const touched = new Set<string>();
  const moves: CellMove[] = [];
  let valuesChanged = false;
  let chartsChanged = false;
  const failed = await runOps(
    parsed.plan.ops,
    async (op: WorkbookEditOp) => {
      switch (op.op) {
        case "set_cell": {
          const sheet = needSheet(book, op.sheet);
          if (op.value === undefined && op.formula === undefined && !op.style) throw new EditError("Give value, formula or style");
          const pos = resolveCell(book, sheet, op);
          if (op.value !== undefined || op.formula !== undefined) claimCells(book, sheet, [pos]);
          const r = writeCell(book, sheet, pos, { value: op.value, formula: op.formula, style: op.style });
          const styleOnly = op.value === undefined && op.formula === undefined;
          if (!styleOnly || (op.style?.numberFormat && usesShownPrecision(book))) {
            touched.add(sheet.name.toLowerCase());
            valuesChanged = true;
          }
          const what = styleOnly ? "style" : `${q(r.before || "(empty)")} -> ${q(r.after || "(empty)")}`;
          return `'${sheet.name}'!${r.ref}${op.column ? ` (${op.column} / ${op.row})` : ""}: ${what}${op.style && (op.value !== undefined || op.formula !== undefined) ? " + style" : ""}`;
        }
        case "set_range": {
          const sheet = needSheet(book, op.sheet);
          const start = topLeft(op.ref);
          let n = 0;
          claimCells(book, sheet, cellsGiven(op.values, start));
          op.values.forEach((row, i) =>
            row.forEach((cell, j) => {
              if (cell === null) return;
              const pos = { col: start.col + j, row: start.row + i };
              writeCell(book, sheet, pos, typeof cell === "object" ? { formula: cell.formula, style: op.style } : { value: cell, style: op.style });
              n++;
            }),
          );
          touched.add(sheet.name.toLowerCase());
          valuesChanged = true;
          const width = Math.max(...op.values.map((r) => r.length));
          const end = formatRef({ col: start.col + Math.max(0, width - 1), row: start.row + op.values.length - 1 });
          return `'${sheet.name}'!${formatRef(start)}:${end}: ${n} cell${n === 1 ? "" : "s"} written${op.style ? " + style" : ""}`;
        }
        case "set_column_width": {
          const sheet = needSheet(book, op.sheet);
          return setColumnWidth(book, sheet, op.columns, op.width);
        }
        case "delete_sheet": {
          const sheet = needSheet(book, op.sheet);
          const r = deleteSheet(book, sheet);
          warnings.push(...r.warnings);
          valuesChanged = true;
          for (const s of book.sheets()) touched.add(s.name.toLowerCase());
          return r.summary;
        }
        case "insert_rows": {
          const sheet = needSheet(book, op.sheet);
          if ((op.before === undefined) === (op.after === undefined)) throw new EditError("Give before or after (a row number or a row label)");
          const anchor = findRow(book, sheet, (op.before ?? op.after)!);
          const at = op.before !== undefined ? anchor : anchor + 1;
          const count = op.count ?? Math.max(1, op.values?.length ?? 1);
          // A line added under the last line of a block with a total (or of a table) joins the block.
          const grow = insertJoinsBlock(book, sheet, at);
          const report = applyRowOp(book, sheet, { kind: "insert", at, count, grow });
          moves.push({ kind: "insert", sheet: sheet.name, at, count });
          if (op.copyStyle) copyRowStyle(book, sheet, at - 1, at, count);
          const startCol = op.startColumn ? colToNum(op.startColumn) : 1;
          const written = cellsGiven((op.values ?? []).slice(0, count), { col: startCol, row: at });
          claimCells(book, sheet, written);
          (op.values ?? []).slice(0, count).forEach((row, i) =>
            row.forEach((cell, j) => {
              if (cell === null) return;
              const pos = { col: startCol + j, row: at + i };
              if (typeof cell === "object") writeCell(book, sheet, pos, { formula: cell.formula });
              else writeCell(book, sheet, pos, { value: cell });
            }),
          );
          // Columns that compute in the row above compute in the new rows too, unless a value was given.
          let filled = 0;
          if (op.copyStyle && at > 1) {
            const given = new Set(written.map(formatRef));
            const blocks = resultBlocks(book.pkg.need(sheet.part));
            const rows = count === 1 ? `row ${at}` : `rows ${at} to ${at + count - 1}`;
            for (const b of blocks) {
              if (isOneCell(b) || b.dynamic || b.to.row !== at - 1) continue;
              const cols = Array.from({ length: b.to.col - b.from.col + 1 }, (_, i) => b.from.col + i);
              if (cols.every((col) => given.has(formatRef({ col, row: at })))) continue;
              warnings.push(`The ${b.kind} in ${b.ref} (${b.range}) on '${sheet.name}' does not fill ${rows}. If the new cells under it need a result, write it with set_cell.`);
            }
            for (const c of book.cells(sheet)) {
              const p = parseRef(c.ref);
              if (!p || p.row !== at - 1 || !c.formula) continue;
              const block = blocks.find((b) => b.ref === c.ref);
              if (block && !isOneCell(block)) continue;
              for (let r = at; r < at + count; r++) {
                const ref = formatRef({ col: p.col, row: r });
                if (given.has(ref)) continue;
                writeCell(book, sheet, { col: p.col, row: r }, { formula: translateFormula(c.formula, r - p.row, 0), ...(block ? { array: { cm: block.cm } } : {}) });
                filled++;
              }
            }
          }
          // Without a total under them, ranges that stop just above the new rows are named for the model to check.
          const missed = grow ? [] : rangesEndingAbove(book, sheet, at, count);
          if (missed.length) {
            const rows = count === 1 ? `Row ${at}` : `Rows ${at}-${at + count - 1}`;
            warnings.push(
              `${rows} on '${sheet.name}' went in right under a range these formulas end above, so they leave the new rows out: ${missed.slice(0, 5).join("; ")}${missed.length > 5 ? `; ... (${missed.length - 5} more)` : ""}. If the new rows belong in that range, change the formula with set_cell.`,
            );
          }
          touched.add(sheet.name.toLowerCase());
          valuesChanged = true;
          return `'${sheet.name}': inserted ${count} row${count === 1 ? "" : "s"} at row ${at}; ${report.formulas} formula${report.formulas === 1 ? "" : "s"} and ${report.refs} range${report.refs === 1 ? "" : "s"} shifted${filled ? `; ${filled} formula${filled === 1 ? "" : "s"} filled down from row ${at - 1}` : ""}${grow ? `; ranges that ended on row ${at - 1} (totals, table, charts) now take in the new rows` : ""}`;
        }
        case "delete_rows": {
          const sheet = needSheet(book, op.sheet);
          const at = findRow(book, sheet, op.row);
          const report = applyRowOp(book, sheet, { kind: "delete", at, count: op.count });
          moves.push({ kind: "delete", sheet: sheet.name, at, count: op.count });
          touched.add(sheet.name.toLowerCase());
          valuesChanged = true;
          if (report.removed.length) warnings.push(`Deleting rows ${at}-${at + op.count - 1} on '${sheet.name}' removed: ${report.removed.join(", ")}`);
          return `'${sheet.name}': deleted row${op.count === 1 ? "" : "s"} ${at}${op.count > 1 ? `-${at + op.count - 1}` : ""}; ${report.formulas} formula${report.formulas === 1 ? "" : "s"} and ${report.refs} range${report.refs === 1 ? "" : "s"} shifted`;
        }
        case "add_sheet": {
          await addSheet(book, op.sheet, op.position);
          moves.push({ kind: "add", sheet: op.sheet.name });
          touched.add(op.sheet.name.toLowerCase());
          valuesChanged = true;
          return `added sheet ${q(op.sheet.name)}${op.position ? ` at tab ${op.position}` : ""}`;
        }
        case "update_chart": {
          const r = updateWorkbookChart(book, op, (name) => needSheet(book, name));
          for (const s of r.sheets) touched.add(s.toLowerCase());
          chartsChanged = true;
          return r.summary;
        }
        case "rename_sheet": {
          const sheet = needSheet(book, op.sheet);
          const n = renameSheet(book, sheet, op.to);
          moves.push({ kind: "rename", from: sheet.name, to: op.to });
          touched.add(op.to.toLowerCase());
          valuesChanged = true;
          return `renamed sheet ${q(sheet.name)} to ${q(op.to)}; ${n} formula part${n === 1 ? "" : "s"} updated`;
        }
      }
    },
    changes,
  );
  if (failed) return failed;

  if (valuesChanged) dropCalcChain(book);
  // Styles, column widths and chart edits change no value. A recalculation would only replace saved results
  // on cells the plan did not name (TODAY(), or what LibreOffice computes differently).
  const r = valuesChanged || (!chartsChanged && lacksResults(book)) ? await recalc(book, parsed.plan.recalc, opts.tools, { bytes, moves }) : { by: null, updated: 0, sheets: [], errors: [], note: undefined };
  if (r.note) warnings.push(r.note);
  if (r.by) changes.push(`recalculated with LibreOffice: ${r.updated} cached formula result${r.updated === 1 ? "" : "s"} updated`);
  for (const e of r.errors.slice(0, 10)) warnings.push(`'${e.sheet}'!${e.ref}${e.formula ? ` =${e.formula}` : ""} evaluates to ${e.error}`);
  // A chart also goes stale when its numbers rest on an edited cell of another sheet.
  for (const s of r.sheets) touched.add(s.toLowerCase());
  const { changed: charts, unread } = refreshChartCaches(book, touched);
  if (charts) changes.push(`${charts} chart cache${charts === 1 ? "" : "s"} refreshed`);
  if (unread.size) {
    const stale = book.sheets().flatMap((s) =>
      sheetCharts(book, s).flatMap(({ part, title }, i) => (unread.has(part) ? [`'${s.name}' chart ${i + 1}${title ? ` "${title}"` : ""} (${unread.get(part)!.join(", ")})`] : [])),
    );
    if (stale.length) warnings.push(`These charts read a name with a formula, or whole columns or rows. Their saved numbers were not refreshed and can be old until Excel opens the file: ${stale.slice(0, 5).join("; ")}${stale.length > 5 ? `; ... (${stale.length - 5} more)` : ""}. To refresh them here, give plain ranges with update_chart.`);
  }
  // A #REF! a row delete left behind is worth a warning even without a recalc.
  for (const [name, n] of refErrors()) if (n > (refsBefore.get(name) ?? 0)) warnings.push(`Sheet '${name}' has ${n - (refsBefore.get(name) ?? 0)} new #REF! reference${n - (refsBefore.get(name) ?? 0) === 1 ? "" : "s"} after the edit: a formula read a deleted row`);

  const saved = pkg.save();
  return { ok: true, dryRun: !!opts.dryRun, ...(opts.dryRun ? {} : { bytes: saved.bytes }), changes, parts: saved.changes, warnings };
}

/** The cells that rows of values write to: all but the nulls. */
function cellsGiven(values: readonly (readonly unknown[])[], start: CellPos): CellPos[] {
  return values.flatMap((row, i) => row.flatMap((cell, j) => (cell === null ? [] : [{ col: start.col + j, row: start.row + i }])));
}

/** A short outline for anchors: sheets, their used range, header row and row labels. */
export function outlineWorkbook(bytes: Uint8Array, maxLabels = 12): string[] {
  const book = new Book(new OfficePackage(bytes));
  const out: string[] = [];
  for (const s of book.sheets()) {
    const cells = book.cells(s);
    const texts = cells.filter((c) => !c.formula && c.text.trim() && !/^-?[\d.,E+-]+$/.test(c.text));
    let maxRow = 0;
    let maxCol = 0;
    for (const c of cells) {
      const p = parseRef(c.ref)!;
      maxRow = Math.max(maxRow, p.row);
      maxCol = Math.max(maxCol, p.col);
    }
    // Header row: the first row with three or more text cells, else the first text row.
    const byRow = new Map<number, string[]>();
    for (const c of texts) {
      const p = parseRef(c.ref)!;
      byRow.set(p.row, [...(byRow.get(p.row) ?? []), c.text]);
    }
    const header = [...byRow.entries()].sort((a, b) => a[0] - b[0]).find(([, t]) => t.length >= 3);
    const labels = texts.filter((c) => parseRef(c.ref)!.col === 1 && (!header || parseRef(c.ref)!.row > header[0])).map((c) => c.text);
    out.push(`[Sheet "${s.name}"${s.hidden ? " (hidden)" : ""}] ${maxRow ? `A1:${formatRef({ col: maxCol, row: maxRow })}` : "empty"}`);
    if (header) out.push(`  header row ${header[0]}: ${header[1].join(" | ")}`);
    if (labels.length) out.push(`  row labels: ${labels.slice(0, maxLabels).join(", ")}${labels.length > maxLabels ? `, ... (${labels.length - maxLabels} more)` : ""}`);
  }
  return out;
}

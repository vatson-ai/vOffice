import { findOfficeTools, recalcWorkbook, type FormulaError, type OfficeTools } from "@vatsonai/office-render";
import { OfficePackage } from "../package";
import { formatRef, parseRef } from "../refs";
import { applySplices, attr, decodeXml, descendants, escapeText, inner, kid, kids, parseXml, path, startTag, withAttr, type Splice } from "../xml";
import { Book } from "./book";
import { addMissingCells } from "./blocks";
import { resultCells, unshare } from "./cells";
import { chartCellReader } from "./chart-cells";
import { fitDynamicArrays } from "./spill";
import { callsUnknown, cellKey, restsOnUncomputed, type SavedFormula } from "./uncomputed";

// Keeping cached values coherent after an edit: formula results come from a
// LibreOffice recalculation copied back into our own XML (only cells whose
// value changed are touched), and chart caches are rebuilt from the cells
// they point at. Without LibreOffice the workbook asks Excel to recalculate
// on open (fullCalcOnLoad).

export interface RecalcReport {
  by: "libreoffice" | null;
  /** Cells with a formula result whose cached value changed. */
  updated: number;
  /** The sheets of those cells. */
  sheets: string[];
  errors: FormulaError[];
  note?: string;
}

interface FormulaValue {
  t: string;
  v: string;
  formula: string;
  /** The cell with the array formula or data table that fills this one. */
  filledBy?: string;
}

/** Cells that show a formula result with their saved values, per sheet name. */
function formulaValues(bytes: Uint8Array): Map<string, Map<string, FormulaValue>> {
  const book = new Book(new OfficePackage(bytes));
  const out = new Map<string, Map<string, FormulaValue>>();
  for (const s of book.sheets()) {
    const xml = book.pkg.need(s.part);
    const map = new Map<string, FormulaValue>();
    for (const { c, ref, f, block } of resultCells(xml)) {
      const v = kid(c, "v");
      let t = attr(xml, c, "t") ?? "n";
      let value = v ? decodeXml(inner(xml, v)) : "";
      if (t === "s") {
        value = book.strings()[Number(value)] ?? "";
        t = "str";
      }
      const source = f ?? block!.f;
      map.set(ref, { t, v: value, formula: decodeXml(inner(xml, source)), ...(f ? {} : { filledBy: block!.ref }) });
    }
    out.set(s.name.toLowerCase(), map);
  }
  return out;
}

type Values = ReturnType<typeof formulaValues>;

const savedFormulas = (values: Values): SavedFormula[] =>
  [...values].flatMap(([sheet, cells]) => [...cells].map(([ref, c]) => ({ sheet, ref, formula: c.filledBy ?? c.formula })));

interface ValueChange {
  sheet: string;
  part: string;
  ref: string;
  formula: string;
  /** The cell that holds the formula: this one, or the one that fills it. */
  source: string;
  /** The result in the file; undefined when the cell has none. */
  saved?: string;
  /** The recalculation turned a saved good result into this error. */
  error?: string;
  splice: Splice;
}

/** LibreOffice writes 15 significant digits where Excel writes 17. */
const sameNumber = (a: string, b: string): boolean => Number(a) === Number(b) || Number(a).toPrecision(15) === Number(b).toPrecision(15);

const sameValue = (a: FormulaValue, b: FormulaValue): boolean => a.t === b.t && (a.v === b.v || (a.t === "n" && sameNumber(a.v, b.v)));

/** The formula cells whose saved result differs from the recalculated one. */
function changedValues(book: Book, values: Values): ValueChange[] {
  const out: ValueChange[] = [];
  for (const s of book.sheets()) {
    const fresh = values.get(s.name.toLowerCase());
    if (!fresh) continue;
    const xml = book.pkg.need(s.part);
    for (const { c, ref, f, block } of resultCells(xml)) {
      const result = fresh.get(ref);
      if (!result) continue;
      const v = kid(c, "v");
      const is = kid(c, "is");
      const type = attr(xml, c, "t") ?? "n";
      const t = type === "s" || type === "inlineStr" ? "str" : type;
      // LibreOffice saves TRUE and FALSE from an array formula as 1 and 0.
      const want = block && t === "b" && result.t === "n" && /^[01]$/.test(result.v) ? { ...result, t } : result;
      const saved = v || is ? (type === "s" || is ? book.readCell(xml, c).text : decodeXml(inner(xml, v!))) : undefined;
      if (saved === want.v && t === want.t) continue;
      if (saved !== undefined && t === want.t && want.t === "n" && sameNumber(saved, want.v)) continue;
      if (saved === undefined && !f && want.v === "") continue;
      const tag = withAttr(startTag(xml, c), "t", want.t === "n" ? undefined : want.t).replace(/\s*\/>$/, ">");
      const vName = c.name.replace(/c$/, "v");
      const body = `${f ? xml.slice(f.start, f.end) : ""}<${vName}>${escapeText(want.v)}</${vName}>`;
      const rest = c.selfClosing ? "" : xml.slice((v ?? is ?? f)?.end ?? c.openEnd, c.closeStart);
      out.push({
        sheet: s.name,
        part: s.part,
        ref,
        formula: decodeXml(inner(xml, f ?? block!.f)),
        source: f ? ref : block!.ref,
        saved,
        ...(saved !== undefined && t !== "e" && want.t === "e" ? { error: want.v } : {}),
        splice: { start: c.start, end: c.end, text: `${tag}${body}${rest}</${c.name}>` },
      });
    }
  }
  return out;
}

const sheetsOf = (changes: readonly ValueChange[]): string[] => [...new Set(changes.map((c) => c.sheet))];

function applyValues(book: Book, changes: readonly ValueChange[]): void {
  for (const part of new Set(changes.map((c) => c.part))) {
    book.pkg.write(part, applySplices(book.pkg.need(part), changes.filter((c) => c.part === part).map((c) => c.splice)));
  }
}

/** An op that moves cells, for tracing a cell back to its place in the file before the edit. */
export type CellMove =
  | { kind: "insert" | "delete"; sheet: string; at: number; count: number }
  | { kind: "rename"; from: string; to: string }
  | { kind: "add"; sheet: string };

/** Where a cell was before the moves; null when the edit made it. */
function originOf(sheet: string, ref: string, moves: readonly CellMove[]): { sheet: string; ref: string } | null {
  let name = sheet.toLowerCase();
  const pos = { ...parseRef(ref)! };
  for (const m of [...moves].reverse()) {
    if (m.kind === "rename") {
      if (m.to.toLowerCase() === name) name = m.from.toLowerCase();
    } else if (m.sheet.toLowerCase() === name) {
      if (m.kind === "add") return null;
      if (pos.row < m.at) continue;
      if (m.kind === "delete") pos.row += m.count;
      else if (pos.row < m.at + m.count) return null;
      else pos.row -= m.count;
    }
  }
  return { sheet: name, ref: formatRef(pos) };
}

/** True when the workbook itself says its saved results may be out of date. */
function asksFullCalc(book: Book): boolean {
  const calc = path(parseXml(book.workbookXml), "workbook", "calcPr");
  return !!calc && ["1", "true"].includes(attr(book.workbookXml, calc, "fullCalcOnLoad") ?? "");
}

/** True when the workbook computes with the numbers as shown, so a number format changes results. */
export function usesShownPrecision(book: Book): boolean {
  const calc = path(parseXml(book.workbookXml), "workbook", "calcPr");
  return !!calc && ["0", "false"].includes(attr(book.workbookXml, calc, "fullPrecision") ?? "");
}

/** True when a formula cell has no saved result, as in files that other libraries write. */
export function lacksResults(book: Book): boolean {
  return book.sheets().some((s) => {
    const data = path(parseXml(book.pkg.need(s.part)), "worksheet", "sheetData");
    return !!data && kids(data, "row").some((row) => kids(row, "c").some((c) => kid(c, "f") && !kid(c, "v")));
  });
}

/** Sets fullCalcOnLoad so Excel recalculates when it opens the file. */
export function markFullCalc(book: Book): void {
  const xml = book.workbookXml;
  const root = parseXml(xml);
  const wb = path(root, "workbook")!;
  const calc = kid(wb, "calcPr");
  if (calc) {
    if (attr(xml, calc, "fullCalcOnLoad") === "1") return;
    book.pkg.write(book.workbookPart, xml.slice(0, calc.start) + withAttr(startTag(xml, calc), "fullCalcOnLoad", "1") + xml.slice(calc.openEnd));
    return;
  }
  // calcPr sits after definedNames and before the elements that follow it.
  const later = wb.children.find((c) => ["oleSize", "customWorkbookViews", "pivotCaches", "smartTagPr", "smartTagTypes", "webPublishing", "fileRecoveryPr", "webPublishObjects", "extLst"].includes(c.local));
  const at = later ? later.start : wb.closeStart;
  const prefix = wb.name.includes(":") ? `${wb.name.split(":")[0]}:` : "";
  book.pkg.write(book.workbookPart, xml.slice(0, at) + `<${prefix}calcPr fullCalcOnLoad="1"/>` + xml.slice(at));
}

/** Removes calcChain.xml: Excel rebuilds it, and a stale one makes it repair the file. */
export function dropCalcChain(book: Book): void {
  const chain = book.pkg.related(book.workbookPart, "calcChain")[0];
  if (!chain) return;
  book.pkg.remove(chain.name);
  book.pkg.removeRel(book.workbookPart, chain.id);
  book.pkg.removeOverride(chain.name);
}

interface CellAt {
  sheet: string;
  ref: string;
}

/** A copy of the workbook in which these formula cells are plain values: their saved results. */
function asConstants(bytes: Uint8Array, cells: readonly CellAt[]): Uint8Array {
  const book = new Book(new OfficePackage(bytes));
  const keys = new Set(cells.map((c) => cellKey(c.sheet, c.ref)));
  for (const s of book.sheets()) {
    if (!cells.some((c) => c.sheet.toLowerCase() === s.name.toLowerCase())) continue;
    unshare(book, s, () => true);
    const xml = book.pkg.need(s.part);
    const data = path(parseXml(xml), "worksheet", "sheetData");
    const splices: Splice[] = [];
    for (const row of data ? kids(data, "row") : [])
      for (const c of kids(row, "c")) {
        const f = kid(c, "f");
        if (f && keys.has(cellKey(s.name, attr(xml, c, "r") ?? ""))) splices.push({ start: f.start, end: f.end, text: "" });
      }
    book.pkg.write(s.part, applySplices(xml, splices));
  }
  return book.pkg.save().bytes;
}

/** The file before the edit, and the ops since then that moved cells. */
export interface BeforeEdit {
  bytes: Uint8Array;
  moves: readonly CellMove[];
}

/** True when a formula fills as many cells as its result needs, which only Excel can lay out again. */
function hasDynamicArrays(book: Book): boolean {
  return book.sheets().some((s) => {
    const xml = book.pkg.need(s.part);
    return xml.includes('t="array"') && resultCells(xml).some((r) => r.block?.dynamic);
  });
}

export async function recalc(book: Book, mode: "auto" | "never", tools: OfficeTools | null | undefined, before: BeforeEdit): Promise<RecalcReport> {
  const found = mode === "never" ? null : tools === undefined ? findOfficeTools() : tools;
  if (!found) {
    markFullCalc(book);
    return { by: null, updated: 0, sheets: [], errors: [], note: mode === "never" ? "Formula results were not refreshed (recalc: never); Excel recalculates on open." : "LibreOffice is not installed here: formula results were not refreshed; Excel recalculates on open." };
  }
  const compute = async () => {
    const { bytes } = book.pkg.save();
    const result = await recalcWorkbook(bytes, { tools: found });
    const values = formulaValues(result.bytes);
    // Some libraries save only the first cell of an array formula, and a row that goes into a dynamic array is empty.
    for (const s of book.sheets()) {
      addMissingCells(book, s, [...(values.get(s.name.toLowerCase()) ?? [])].flatMap(([ref, r]) => (r.filledBy && r.v !== "" ? [ref] : [])));
    }
    return { bytes, result, values, changes: changedValues(book, values) };
  };
  let run = await compute();
  let resized: string[] = [];
  if (hasDynamicArrays(book)) {
    // A size that rests on a function LibreOffice does not have says nothing.
    const unknown = restsOnUncomputed(book, savedFormulas(run.values), new Set(run.changes.filter((c) => c.error === "#NAME?").map((c) => cellKey(c.sheet, c.ref))));
    resized = await fitDynamicArrays(book, found, (sheet, ref) => !unknown.has(cellKey(sheet, ref)));
    if (resized.length) run = await compute();
  }
  const { bytes, result, values, changes } = run;
  // Add-ins, LAMBDA, cube and pivot functions fail in LibreOffice but not in Excel. A cell that
  // already failed here before the edit says nothing about the edit, so its saved result stays.
  const outdated = asksFullCalc(book);
  const open = changes.filter((c) => c.saved !== undefined && !c.formula.includes("#REF!") && !(outdated && Number(c.saved) === 0));
  const suspects = open.filter((c) => c.error && !(outdated && ["#DIV/0!", "#N/A", "#NUM!"].includes(c.error)));
  // IFERROR, ISERROR or COUNT can hide such a failure behind a fallback. Those results count as failed when
  // they rest on a failed cell and LibreOffice did not arrive at the saved result before the edit either.
  const uncomputed = open.length ? restsOnUncomputed(book, savedFormulas(values), new Set(suspects.map((c) => cellKey(c.sheet, c.ref)))) : new Set<string>();
  const hidden = open.filter((c) => !c.error && uncomputed.has(cellKey(c.sheet, c.ref)));
  const kept: { change: ValueChange; at: CellAt }[] = [];
  const was = suspects.length || hidden.length ? formulaValues(before.bytes) : new Map<string, Map<string, FormulaValue>>();
  if (suspects.length || hidden.length) {
    const old = formulaValues((await recalcWorkbook(before.bytes, { tools: found })).bytes);
    for (const c of [...suspects, ...hidden]) {
      const at = originOf(c.sheet, c.ref, before.moves);
      const then = at && old.get(at.sheet)?.get(at.ref);
      const saved = at && was.get(at.sheet)?.get(at.ref);
      if (then && (c.error ? then.t === "e" : saved && !sameValue(saved, then))) kept.push({ change: c, at });
    }
  }
  if (!kept.length) {
    applyValues(book, changes);
    if (hasDynamicArrays(book)) markFullCalc(book);
    return { by: "libreoffice", updated: changes.length, sheets: [...new Set([...sheetsOf(changes), ...resized])], errors: result.errors };
  }

  // With the saved results of the unknown functions in place as values, LibreOffice can compute most formulas
  // that read them. One that still misses its saved result in the file before the edit keeps that result too.
  const callers = new Set(kept.filter(({ change: c }) => callsUnknown(values.get(c.sheet.toLowerCase())?.get(c.ref)?.formula ?? "")));
  let fixed = kept;
  if (callers.size && callers.size < kept.length) {
    const probe = formulaValues((await recalcWorkbook(asConstants(before.bytes, [...callers].map((k) => k.at)), { tools: found })).bytes);
    fixed = kept.filter((k) => {
      if (callers.has(k)) return true;
      const then = probe.get(k.at.sheet)?.get(k.at.ref);
      const saved = was.get(k.at.sheet)?.get(k.at.ref);
      return !then || !saved || !sameValue(saved, then);
    });
  }
  const isFixed = new Set(fixed.map(({ change: c }) => cellKey(c.sheet, c.ref)));
  // A cell without a saved result stays empty when the formula that fills it keeps its results.
  for (const c of changes) if (c.saved === undefined && isFixed.has(cellKey(c.sheet, c.source))) isFixed.add(cellKey(c.sheet, c.ref));
  let applied = changes.filter((c) => !isFixed.has(cellKey(c.sheet, c.ref)));
  let errors = result.errors;
  if ([...uncomputed].some((key) => !isFixed.has(key))) {
    const last = await recalcWorkbook(asConstants(bytes, fixed.map((k) => k.change)), { tools: found });
    applied = changedValues(book, formulaValues(last.bytes)).filter((c) => !isFixed.has(cellKey(c.sheet, c.ref)));
    errors = last.errors;
  }
  applyValues(book, applied);
  markFullCalc(book);
  const names = [...new Set(fixed.map(({ change: c }) => `'${c.sheet}'!${c.source}`))];
  return {
    by: "libreoffice",
    updated: applied.length,
    sheets: [...new Set([...sheetsOf(applied), ...resized])],
    errors: errors.filter((e) => !isFixed.has(cellKey(e.sheet, e.ref))),
    note: `LibreOffice cannot compute ${names.length} formula${names.length === 1 ? "" : "s"} (${names.slice(0, 5).join(", ")}${names.length > 5 ? ", ..." : ""}), so the saved results were kept. They, and the results that read them, can be out of date until Excel recalculates on open.`,
  };
}

/**
 * Rebuilds chart caches from the cells they point at. Returns the count of caches changed, and by chart part
 * the references to touched sheets whose cells only Excel can tell.
 */
export function refreshChartCaches(book: Book, touched: ReadonlySet<string>): { changed: number; unread: Map<string, string[]> } {
  const unread = new Map<string, string[]>();
  const pkg = book.pkg;
  const charts = pkg.names.filter((n) => /^xl\/charts\/chart[^/]*\.xml$/.test(n));
  if (!charts.length) return { changed: 0, unread };
  const cellText = new Map<string, Map<string, { text: string; numeric: boolean }>>();
  const cellsOf = (sheet: string) => {
    const key = sheet.toLowerCase();
    let m = cellText.get(key);
    if (!m) {
      m = new Map();
      const s = book.sheet(sheet);
      if (s) {
        const xml = pkg.need(s.part);
        const data = path(parseXml(xml), "worksheet", "sheetData");
        for (const row of data ? kids(data, "row") : [])
          for (const c of kids(row, "c")) {
            const r = book.readCell(xml, c);
            const t = attr(xml, c, "t") ?? "n";
            m.set(r.ref, { text: r.text, numeric: t === "n" && r.text !== "" && Number.isFinite(Number(r.text)) });
          }
      }
      cellText.set(key, m);
    }
    return m;
  };
  const read = chartCellReader(book);
  let changed = 0;
  for (const name of charts) {
    const xml = pkg.need(name);
    const root = parseXml(xml);
    const splices: Splice[] = [];
    for (const ref of [...descendants(root, "numRef"), ...descendants(root, "strRef")]) {
      const f = kid(ref, "f");
      const cache = kid(ref, ref.local === "numRef" ? "numCache" : "strCache");
      if (!f || !cache || cache.selfClosing) continue;
      const source = decodeXml(inner(xml, f));
      const { cells: pos, sheets } = read(source);
      if (!sheets.some((sheet) => touched.has(sheet))) continue;
      if (!pos) {
        unread.set(name, [...new Set([...(unread.get(name) ?? []), source])]);
        continue;
      }
      const cellAt = ({ sheet, at }: (typeof pos)[number]) => cellsOf(sheet).get(formatRef(at));
      // Text caches over numbers or dates hold formatted text: leave them to Excel.
      if (ref.local === "strRef" && pos.some((p) => cellAt(p)?.numeric)) continue;
      const p = cache.name.split(":")[0];
      const pts: string[] = [];
      pos.forEach((cell, i) => {
        const c = cellAt(cell);
        if (!c || c.text === "") return;
        if (ref.local === "numRef" && !c.numeric) return;
        pts.push(`<${p}:pt idx="${i}"><${p}:v>${escapeText(c.text)}</${p}:v></${p}:pt>`);
      });
      const format = kid(cache, "formatCode");
      const head = format ? xml.slice(format.start, format.end) : "";
      const tail = kids(cache, "extLst").map((e) => xml.slice(e.start, e.end)).join("");
      const body = `${head}<${p}:ptCount val="${pos.length}"/>${pts.join("")}${tail}`;
      if (body !== inner(xml, cache)) {
        splices.push({ start: cache.openEnd, end: cache.closeStart, text: body });
        changed++;
      }
    }
    if (splices.length) pkg.write(name, applySplices(xml, splices));
  }
  return { changed, unread };
}

import { EditError } from "../errors";
import { OfficePackage } from "../package";
import { formatRef, mapRow, noGrow, parseRef, shiftFormula, shiftRange, shiftSqref, splitSheetRef, type RowOp } from "../refs";
import { applySplices, attr, decodeXml, descendants, escapeText, inner, kid, kids, parseXml, path, startTag, withAttr, type Splice, type XmlNode } from "../xml";
import { type Book, rowNumber, type SheetInfo } from "./book";
import { checkRowOp } from "./blocks";
import { unshare } from "./cells";

// Row inserts and deletes, with everything that points at rows kept in step:
// formulas on every sheet, defined names, merged cells, conditional formats,
// data validations, hyperlinks, tables, chart refs, drawing anchors, comments
// and pivot sources.

const FORMULA_ELEMENTS = new Set(["f", "formula", "formula1", "formula2"]);
const REMOVABLE = new Set(["mergeCell", "hyperlink", "conditionalFormatting", "dataValidation", "ignoredError", "protectedRange", "brk"]);

export interface RowOpReport {
  formulas: number;
  refs: number;
  removed: string[];
}

/** Rewrites one sheet's XML for a row op on `target`. */
function rewriteSheet(xml: string, sheetName: string, target: string, op: RowOp, report: RowOpReport): string {
  const isTarget = sheetName.toLowerCase() === target.toLowerCase();
  const root = parseXml(xml);
  const splices: Splice[] = [];
  const formula = (n: XmlNode, row?: number) => {
    if (n.selfClosing) return;
    const text = decodeXml(inner(xml, n));
    const next = shiftFormula(text, { sheet: sheetName, row }, target, op);
    if (next !== text) {
      splices.push({ start: n.openEnd, end: n.closeStart, text: escapeText(next) });
      report.formulas++;
    }
  };
  const walk = (n: XmlNode) => {
    for (const c of n.children) {
      if (c.local === "sheetData") {
        if (isTarget) rows(c);
        else for (const f of descendants(c, "f")) formula(f);
        continue;
      }
      if (FORMULA_ELEMENTS.has(c.local)) {
        formula(c);
        continue;
      }
      if (isTarget && c.local === "sqref" && !c.selfClosing) {
        const text = inner(xml, c);
        const next = shiftSqref(text, op);
        if (next !== text) splices.push({ start: c.openEnd, end: c.closeStart, text: next || "A1" });
      }
      if (isTarget) {
        let tag = startTag(xml, c);
        const before = tag;
        let gone = false;
        // A merged block keeps its size: new rows under it are not part of the merge.
        const own = c.local === "mergeCell" ? noGrow(op) : op;
        for (const a of ["ref", "sqref"]) {
          const v = attr(xml, c, a);
          if (v === undefined) continue;
          const next = shiftSqref(v, own);
          if (!next) {
            gone = true;
            if (!REMOVABLE.has(c.local)) tag = withAttr(tag, a, "A1");
          } else tag = withAttr(tag, a, next);
        }
        const active = attr(xml, c, "activeCell");
        if (active !== undefined) tag = withAttr(tag, "activeCell", shiftRange(active, op) ?? "A1");
        if (c.local === "brk") {
          const id = Number(attr(xml, c, "id"));
          // The id is the last row before the break; the break belongs to the row under it.
          const r = mapRow(id + 1, op);
          if (r === null || r === 1) gone = true;
          else tag = withAttr(tag, "id", String(r - 1));
        }
        if (gone && REMOVABLE.has(c.local)) {
          splices.push({ start: c.start, end: c.end, text: "" });
          report.removed.push(c.local === "brk" ? `page break above row ${Number(attr(xml, c, "id")) + 1}` : `${c.local} ${attr(xml, c, "ref") ?? attr(xml, c, "sqref") ?? ""}`.trim());
          continue;
        }
        if (gone && c.local === "dimension") tag = withAttr(tag, "ref", "A1");
        if (tag !== before) {
          splices.push({ start: c.start, end: c.openEnd, text: tag });
          report.refs++;
        }
      }
      walk(c);
    }
  };
  const rows = (data: XmlNode) => {
    for (const row of kids(data, "row")) {
      const r = rowNumber(xml, row);
      const nr = mapRow(r, op);
      if (nr === null) {
        splices.push({ start: row.start, end: row.end, text: "" });
        continue;
      }
      if (nr !== r) splices.push({ start: row.start, end: row.openEnd, text: withAttr(startTag(xml, row), "r", String(nr)) });
      for (const c of kids(row, "c")) {
        const p = parseRef(attr(xml, c, "r") ?? "");
        if (p && nr !== r) splices.push({ start: c.start, end: c.openEnd, text: withAttr(startTag(xml, c), "r", formatRef({ col: p.col, row: nr })) });
        const f = kid(c, "f");
        if (!f) continue;
        const ref = attr(xml, f, "ref");
        if (ref !== undefined) {
          const next = shiftRange(ref, noGrow(op)) ?? formatRef({ col: p?.col ?? 1, row: nr });
          let tag = withAttr(startTag(xml, f), "ref", next);
          // The input cells of a data table are on its own sheet.
          for (const a of ["r1", "r2"]) {
            const input = attr(xml, f, a);
            if (input !== undefined) tag = withAttr(tag, a, shiftRange(input, op) ?? input);
          }
          if (tag !== startTag(xml, f)) splices.push({ start: f.start, end: f.openEnd, text: tag });
        }
        // The row the cell had before the op: a running sum over rows up to it stays a running sum.
        formula(f, r);
      }
    }
  };
  walk(root);
  let out = applySplices(xml, splices);
  if (isTarget) out = fixCounts(out);
  return out;
}

/** Container counts after removals; an empty container goes. */
function fixCounts(xml: string): string {
  const root = parseXml(xml);
  const ws = path(root, "worksheet");
  if (!ws) return xml;
  const splices: Splice[] = [];
  for (const [container, item] of [
    ["mergeCells", "mergeCell"],
    ["dataValidations", "dataValidation"],
    ["hyperlinks", "hyperlink"],
    ["rowBreaks", "brk"],
  ] as const) {
    const n = kid(ws, container);
    if (!n) continue;
    const count = kids(n, item).length;
    if (count === 0) splices.push({ start: n.start, end: n.end, text: "" });
    else if (attr(xml, n, "count") !== undefined && attr(xml, n, "count") !== String(count)) {
      let tag = withAttr(startTag(xml, n), "count", String(count));
      if (container === "rowBreaks" && attr(xml, n, "manualBreakCount") !== undefined) tag = withAttr(tag, "manualBreakCount", String(count));
      splices.push({ start: n.start, end: n.openEnd, text: tag });
    }
  }
  for (const cf of kids(ws, "conditionalFormatting")) if (!attr(xml, cf, "sqref")) splices.push({ start: cf.start, end: cf.end, text: "" });
  return splices.length ? applySplices(xml, splices) : xml;
}

/** Shifts the formulas in a part's `f`-like elements (charts, defined names). */
function rewriteFormulaElements(xml: string, names: ReadonlySet<string>, target: string, op: RowOp): string {
  const root = parseXml(xml);
  const splices: Splice[] = [];
  const walk = (n: XmlNode) => {
    for (const c of n.children) {
      if (names.has(c.local) && !c.selfClosing) {
        const text = decodeXml(inner(xml, c));
        const next = shiftFormula(text, {}, target, op);
        if (next !== text) splices.push({ start: c.openEnd, end: c.closeStart, text: escapeText(next) });
      } else walk(c);
    }
  };
  walk(root);
  return applySplices(xml, splices);
}

/** Inserts or deletes rows on one sheet and keeps every reference in step. */
export function applyRowOp(book: Book, sheet: SheetInfo, op: RowOp): RowOpReport {
  const report: RowOpReport = { formulas: 0, refs: 0, removed: [] };
  const pkg = book.pkg;
  const target = sheet.name;
  const lower = target.toLowerCase();
  const sheets = book.sheets();

  // Tables on the target: a delete may not take a header row.
  const tables = pkg.related(sheet.part, "table").map((t) => t.name);
  if (op.kind === "delete") {
    for (const t of tables) {
      const xml = pkg.need(t);
      const ref = /<(?:\w+:)?table\b[^>]*\bref="([^"]+)"/.exec(xml)?.[1];
      const name = /<(?:\w+:)?table\b[^>]*\bdisplayName="([^"]+)"/.exec(xml)?.[1] ?? t;
      const [a] = (ref ?? "A1").split(":");
      const head = parseRef(a!)!.row;
      if (head >= op.at && head < op.at + op.count) throw new EditError(`Rows ${op.at} to ${op.at + op.count - 1} include the header row of table "${name}" (${ref}); delete data rows only`);
    }
  }

  checkRowOp(book, sheet, op);

  // Shared formulas that touch the target are written out first, so each cell shifts on its own.
  for (const s of sheets) {
    const own = s.name.toLowerCase() === lower;
    unshare(book, s, (f) => own || f.toLowerCase().includes(lower));
  }

  for (const s of sheets) {
    const xml = pkg.need(s.part);
    const next = rewriteSheet(xml, s.name, target, op, report);
    if (next !== xml) pkg.write(s.part, next);
  }

  // Defined names.
  const wb = book.workbookXml;
  const wbNext = rewriteFormulaElements(wb, new Set(["definedName"]), target, op);
  if (wbNext !== wb) pkg.write(book.workbookPart, wbNext);

  // Charts anywhere in the package.
  for (const name of pkg.names.filter((n) => /^xl\/charts\/chart[^/]*\.xml$/.test(n) || /^xl\/chartsheets\//.test(n))) {
    const xml = pkg.need(name);
    const next = rewriteFormulaElements(xml, new Set(["f"]), target, op);
    if (next !== xml) pkg.write(name, next);
  }

  // Tables on the target sheet.
  for (const t of tables) {
    const xml = pkg.need(t);
    const root = parseXml(xml);
    const splices: Splice[] = [];
    for (const n of [path(root, "table"), path(root, "table", "autoFilter")].filter((x): x is XmlNode => !!x)) {
      const ref = attr(xml, n, "ref");
      if (!ref) continue;
      const next = shiftRange(ref, op);
      if (next && next !== ref) splices.push({ start: n.start, end: n.openEnd, text: withAttr(startTag(xml, n), "ref", next) });
    }
    for (const f of descendants(root, "calculatedColumnFormula")) {
      const text = decodeXml(inner(xml, f));
      const next = shiftFormula(text, { sheet: target }, target, op);
      if (next !== text) splices.push({ start: f.openEnd, end: f.closeStart, text: escapeText(next) });
    }
    const next = applySplices(xml, splices);
    if (next !== xml) pkg.write(t, next);
  }

  // Drawing anchors (0-based rows).
  for (const d of pkg.related(sheet.part, "drawing")) {
    const xml = pkg.need(d.name);
    const next = xml.replace(/(<(\w+:)?(from|to)>[\s\S]*?<(\w+:)?row>)(\d+)(<\/(\w+:)?row>)/g, (_all, pre: string, _p, _k, _q, row: string, post: string) => {
      const r = mapRow(Number(row) + 1, op);
      const idx = r === null ? op.at - 1 : r - 1;
      return `${pre}${Math.max(0, idx)}${post}`;
    });
    if (next !== xml) pkg.write(d.name, next);
  }

  // Comments and their VML shapes.
  for (const c of pkg.related(sheet.part, "comments")) {
    const xml = pkg.need(c.name);
    const root = parseXml(xml);
    const splices: Splice[] = [];
    for (const n of descendants(root, "comment")) {
      const ref = attr(xml, n, "ref") ?? "";
      const next = shiftRange(ref, op);
      if (next === null) {
        splices.push({ start: n.start, end: n.end, text: "" });
        report.removed.push(`comment ${ref}`);
      } else if (next !== ref) splices.push({ start: n.start, end: n.openEnd, text: withAttr(startTag(xml, n), "ref", next) });
    }
    const next = applySplices(xml, splices);
    if (next !== xml) pkg.write(c.name, next);
  }
  for (const v of pkg.related(sheet.part, "vmlDrawing")) {
    const xml = pkg.need(v.name);
    const next = xml
      .replace(/<v:shape\b[\s\S]*?<\/v:shape>/g, (shape) => {
        const m = /<x:Row>(\d+)<\/x:Row>/.exec(shape);
        if (!m) return shape;
        const r = mapRow(Number(m[1]) + 1, op);
        if (r === null) return "";
        return shape
          .replace(/<x:Row>\d+<\/x:Row>/, `<x:Row>${r - 1}</x:Row>`)
          .replace(/<x:Anchor>([^<]*)<\/x:Anchor>/, (_a, list: string) => {
            const p = list.split(",").map((s) => s.trim());
            for (const i of [2, 6]) {
              if (p[i] === undefined) continue;
              const rr = mapRow(Number(p[i]) + 1, op);
              p[i] = String(Math.max(0, (rr ?? op.at) - 1));
            }
            return `<x:Anchor>${p.join(", ")}</x:Anchor>`;
          });
      });
    if (next !== xml) pkg.write(v.name, next);
  }

  // Pivot sources on the target sheet.
  for (const name of pkg.names.filter((n) => /^xl\/pivotCache\/pivotCacheDefinition[^/]*\.xml$/.test(n))) {
    const xml = pkg.need(name);
    const next = xml.replace(/<(\w+:)?worksheetSource\b[^>]*>/g, (tag) => {
      const s = /\bsheet="([^"]*)"/.exec(tag)?.[1];
      const ref = /\bref="([^"]*)"/.exec(tag)?.[1];
      if (!s || !ref || decodeXml(s).toLowerCase() !== lower) return tag;
      return withAttr(tag, "ref", shiftRange(ref, op) ?? ref);
    });
    if (next !== xml) pkg.write(name, next);
  }
  return report;
}

/** Copies the look of row `from` into new empty rows `at..at+count-1` (after an insert). */
export function copyRowStyle(book: Book, sheet: SheetInfo, from: number, at: number, count: number): void {
  if (from < 1) return;
  const xml = book.pkg.need(sheet.part);
  const root = parseXml(xml);
  const data = path(root, "worksheet", "sheetData");
  if (!data || data.selfClosing) return;
  const rows = kids(data, "row");
  const src = rows.find((r) => rowNumber(xml, r) === from);
  if (!src) return;
  const keep = ["s", "customFormat", "ht", "customHeight", "spans"]
    .map((a) => [a, attr(xml, src, a)] as const)
    .filter(([, v]) => v !== undefined)
    .map(([a, v]) => ` ${a}="${v}"`)
    .join("");
  const styled = kids(src, "c")
    .map((c) => ({ p: parseRef(attr(xml, c, "r") ?? ""), s: attr(xml, c, "s") }))
    .filter((c): c is { p: NonNullable<typeof c.p>; s: string } => !!c.p && !!c.s && c.s !== "0");
  const rowName = src.name;
  const cellName = src.name.includes(":") ? `${src.name.split(":")[0]}:c` : "c";
  let text = "";
  for (let r = at; r < at + count; r++) {
    text += `<${rowName} r="${r}"${keep}>${styled.map((c) => `<${cellName} r="${formatRef({ col: c.p.col, row: r })}" s="${c.s}"/>`).join("")}</${rowName}>`;
  }
  const next = rows.find((r) => rowNumber(xml, r) >= at);
  const pos = next ? next.start : data.closeStart;
  book.pkg.write(sheet.part, xml.slice(0, pos) + text + xml.slice(pos));
}

export { OfficePackage, splitSheetRef };

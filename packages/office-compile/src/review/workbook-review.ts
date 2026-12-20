import type { FormulaError } from "@vatsonai/office-render";
import {
  type CellStyle,
  parseCellRef,
  parseRangeRef,
  type RangeAddress,
  rangesOverlap,
  type SheetSpec,
  type SpecIssue,
  type StyleText,
  type TableSpec,
  TYPE_SCALE,
  type WorkbookSpec,
} from "@vatsonai/office-spec";
import { reviewChartData } from "../xlsx/chart-data";
import { hiddenColumns, placeCharts, sheetSizes, visiblyOverlap } from "../xlsx/geometry";
import type { ReviewFinding } from "./deck-review";

// Machine half of the workbook look-and-fix loop. Findings are
// keyed by the workbook design rules (W1..W9) and share `ReviewFinding` with
// the deck loop. Sources: spec warnings (re-keyed), formula errors from the
// LibreOffice recalc (W6) and spec-wide checks below. Every check errs on the
// side of silence: a false warning costs a model round and can make a good
// workbook worse.

/**
 * Every text a reader sees in the workbook, with its spec path, for the
 * writing-style checks (S1..S4): title, sheet names, literal
 * text cells and their comments, table headers and text rows, chart titles,
 * series names and axis titles, validation prompts. Formulas are not text.
 */
export function workbookTexts(spec: WorkbookSpec): StyleText[] {
  const out: StyleText[] = [];
  const push = (path: string, text: unknown) => {
    if (typeof text === "string" && text.trim()) out.push([path, text]);
  };
  push("title", spec.title);
  spec.sheets.forEach((sheet, si) => {
    const sp = `sheets[${si}]`;
    push(`${sp}.name`, sheet.name);
    sheet.cells.forEach((cell, ci) => {
      if (!cell.formula) push(`${sp}.cells[${ci}]`, cell.value);
      push(`${sp}.cells[${ci}].note`, cell.note);
    });
    (sheet.tables ?? []).forEach((t, ti) => {
      const tp = `${sp}.tables[${ti}]`;
      t.columns.forEach((c, k) => push(`${tp}.columns[${k}].header`, c.header));
      t.rows.forEach((row, r) => row.forEach((v, k) => push(`${tp}.rows[${r}][${k}]`, v)));
    });
    (sheet.charts ?? []).forEach((c, ki) => {
      const cp = `${sp}.charts[${ki}]`;
      push(`${cp}.title`, c.title);
      c.series.forEach((s, k) => push(`${cp}.series[${k}].name`, s.name));
      push(`${cp}.yAxis.title`, c.yAxis?.title);
      push(`${cp}.xAxis.title`, c.xAxis?.title);
    });
    (sheet.validations ?? []).forEach((v, vi) => {
      push(`${sp}.validations[${vi}].prompt`, v.prompt);
      push(`${sp}.validations[${vi}].error`, v.error);
    });
  });
  return out;
}

/** Maps a workbook spec warning to the design rule it breaks. */
export function ruleForWorkbookIssue(issue: SpecIssue): string {
  const m = issue.message;
  if (/stored as text/.test(m)) return "W4";
  if (/chart shows one series/.test(m)) return "W8";
  if (/formula|function|sheet ".*" does not exist/i.test(m)) return "W5";
  return "W7";
}

export function findingsFromWorkbookIssues(issues: readonly SpecIssue[]): ReviewFinding[] {
  return issues.map((issue) => ({
    rule: ruleForWorkbookIssue(issue),
    path: issue.path,
    severity: issue.severity,
    message: issue.message,
    source: "spec",
    fixable: true,
  }));
}

/** Spec path of the cell a recalc error sits in; falls back to the A1 address. */
export function locateCell(spec: WorkbookSpec, sheetName: string, ref: string): string {
  const si = spec.sheets.findIndex((s) => s.name.toLowerCase() === sheetName.toLowerCase());
  const addr = parseCellRef(ref);
  if (si < 0 || !addr) return `'${sheetName}'!${ref}`;
  const sheet = spec.sheets[si];
  const ci = sheet.cells.findIndex((c) => {
    const a = parseCellRef(c.ref);
    return a?.row === addr.row && a.col === addr.col;
  });
  if (ci >= 0) return `sheets[${si}].cells[${ci}]`;
  for (const [ti, t] of (sheet.tables ?? []).entries()) {
    const at = parseCellRef(t.at);
    if (!at) continue;
    const r = addr.row - at.row - 1;
    const k = addr.col - at.col;
    if (k >= 0 && k < t.columns.length) {
      if (r >= 0 && r < t.rows.length) return `sheets[${si}].tables[${ti}].rows[${r}][${k}]`;
      if (r === t.rows.length && t.totalsRow) return `sheets[${si}].tables[${ti}].columns[${k}].total`;
    }
  }
  return `sheets[${si}] ${ref}`;
}

/** W6: every error value the recalc found, as a fixable error on its spec path. */
export function findingsFromFormulaErrors(spec: WorkbookSpec, errors: readonly FormulaError[]): ReviewFinding[] {
  return errors.map((e) => ({
    rule: "W6",
    path: locateCell(spec, e.sheet, e.ref),
    severity: "error",
    message: `'${e.sheet}'!${e.ref}${e.formula ? ` =${e.formula}` : ""} evaluates to ${e.error}; fix the reference, or test the divisor with IF before dividing`,
    source: "render",
    fixable: true,
  }));
}

/** Literals a formula may carry: small indexes/precisions, unit conversions, years. */
const ALLOWED_LITERALS = new Set([12, 24, 52, 60, 100, 365, 1000]);
const allowedLiteral = (n: number) =>
  Number.isInteger(n) && ((n >= 0 && n <= 10) || ALLOWED_LITERALS.has(n) || (n >= 1900 && n <= 2100));

/** Formula text with string literals blanked and structured refs (`[@Ár]`) dropped. */
function formulaCode(raw: string): string {
  const f = raw.startsWith("=") ? raw.slice(1) : raw;
  return f.replace(/"(?:[^"]|"")*"/g, '""').replace(/\[[^\]]*\]+/g, "[]");
}

const SHEET_PREFIX = String.raw`(?:'((?:[^']|'')+)'|([A-Za-z_À-ɏ][A-Za-z0-9_.À-ɏ]*))!`;
const A1 = String.raw`\$?[A-Za-z]{1,3}\$?\d{1,7}`;
const REF_RE = new RegExp(String.raw`(?<![A-Za-z0-9_.À-ɏ])(?:${SHEET_PREFIX})?(${A1}(?::${A1})?)(?![A-Za-z0-9_(À-ɏ])`, "g");

/**
 * Integer arguments that count periods or positions, not amounts or rates:
 * function name -> zero-based argument indexes (`IPMT(rate, per, ...)`: per).
 */
const PERIOD_ARGS: Record<string, readonly number[]> = {
  IPMT: [1], PPMT: [1], CUMIPMT: [3, 4], CUMPRINC: [3, 4], EDATE: [1], EOMONTH: [1],
  OFFSET: [1, 2, 3, 4], INDEX: [1, 2], CHOOSE: [0], LARGE: [1], SMALL: [1], ROUND: [1], ROUNDUP: [1], ROUNDDOWN: [1],
};

/** Largest period count read as a position: 100 years of months. */
const MAX_PERIOD = 1200;

/** W2: numeric constants typed into a formula. */
export function hardCodedLiterals(raw: string): number[] {
  const code = formulaCode(raw)
    .replace(new RegExp(SHEET_PREFIX, "g"), "")
    .replace(new RegExp(String.raw`(?<![A-Za-z0-9_.])${A1}(?::${A1})?`, "g"), "R");
  const out: number[] = [];
  // Function and argument index at each point of the formula.
  const stack: { fn: string; arg: number }[] = [];
  let i = 0;
  while (i < code.length) {
    const rest = code.slice(i);
    const name = /^[A-Za-z_À-ɏ][A-Za-z0-9_.À-ɏ]*/.exec(rest)?.[0];
    if (name) {
      i += name.length;
      if (code[i] === "(") {
        stack.push({ fn: name.replace(/^_xlfn\./i, "").toUpperCase(), arg: 0 });
        i++;
      }
      continue;
    }
    const ch = code[i]!;
    if (ch === "(") stack.push({ fn: "", arg: 0 });
    else if (ch === ")") stack.pop();
    else if (ch === "," && stack.length) stack[stack.length - 1]!.arg++;
    const num = /^(\d+(?:\.\d+)?(?:[eE][-+]?\d+)?)(%?)/.exec(rest);
    if (num && !/[\w.]/.test(code[i - 1] ?? "")) {
      const value = Number(num[1]);
      const n = num[2] ? value / 100 : value;
      const before = code.slice(0, i).trimEnd().slice(-1);
      const top = stack[stack.length - 1];
      // An exponent or a period/position argument counts periods: (1+g)^11, IPMT(r,11,n,pv), EDATE(d,11).
      const period = !num[2] && Number.isInteger(value) && value <= MAX_PERIOD && (before === "^" || (top !== undefined && (PERIOD_ARGS[top.fn] ?? []).includes(top.arg)));
      // A percent literal is a rate (only 100% is a plain "all").
      const allowed = period || (num[2] ? value === 100 : allowedLiteral(value));
      if (!allowed && !out.includes(n)) out.push(n);
      i += num[0].length;
      continue;
    }
    i++;
  }
  return out;
}

/** Same-workbook ranges a formula reads, keyed by lower-case sheet name. */
function formulaRefs(raw: string, ownSheet: string): { sheet: string; range: RangeAddress }[] {
  const out: { sheet: string; range: RangeAddress }[] = [];
  for (const m of formulaCode(raw).matchAll(REF_RE)) {
    const sheet = m[1] ? m[1].replaceAll("''", "'") : (m[2] ?? ownSheet);
    const range = parseRangeRef(m[3].replaceAll("$", "").toUpperCase());
    if (range) out.push({ sheet: sheet.toLowerCase(), range });
  }
  return out;
}

/** Functions whose result may be text: a missing number format is not a finding there. */
const TEXT_RESULT = /\b(?:TEXT|CONCAT|CONCATENATE|TEXTJOIN|LEFT|RIGHT|MID|UPPER|LOWER|PROPER|TRIM|VLOOKUP|HLOOKUP|XLOOKUP|INDEX|CHOOSE|IF|IFS|SWITCH|LOOKUP)\s*\(/i;

const isYear = (n: number) => Number.isInteger(n) && n >= 1900 && n <= 2100;

/** A formula that is nothing but one cell reference, e.g. `='Beállítások'!A4`. */
const BARE_REF = new RegExp(String.raw`^\s*(?:${SHEET_PREFIX})?${A1}\s*$`);

interface ChartBox {
  path: string;
  range: RangeAddress;
}

function tableRange(t: TableSpec): RangeAddress | null {
  const at = parseCellRef(t.at);
  if (!at) return null;
  const height = 1 + Math.max(t.rows.length, 1) + (t.totalsRow ? 1 : 0);
  return { start: at, end: { row: at.row + height - 1, col: at.col + t.columns.length - 1 } };
}

/** Spec-wide machine checks (W1, W2, W3, W4, W7, W8). Pure, no engine. */
export function reviewWorkbookSpec(spec: WorkbookSpec): ReviewFinding[] {
  const out: ReviewFinding[] = [];
  const warn = (rule: string, path: string, message: string) =>
    out.push({ rule, path, severity: "warning", message, source: "machine", fixable: true });
  const named = new Map((spec.styles ?? []).map((s) => [s.id, s]));
  const styleOf = (style: string | CellStyle | undefined): CellStyle | undefined =>
    typeof style === "string" ? named.get(style) : style;

  // Every range any formula, name or chart reads; W3 uses it to find unmarked inputs.
  const read: { sheet: string; range: RangeAddress }[] = [];
  for (const n of spec.names ?? []) read.push(...formulaRefs(n.ref, ""));
  spec.sheets.forEach((sheet) => {
    for (const c of sheet.cells) if (c.formula) read.push(...formulaRefs(c.formula, sheet.name));
    for (const t of sheet.tables ?? [])
      for (const row of t.rows) for (const c of row) if (c && typeof c === "object") read.push(...formulaRefs(c.formula, sheet.name));
  });
  const isRead = (sheet: string, row: number, col: number) =>
    read.some((r) => r.sheet === sheet.toLowerCase() && rangesOverlap(r.range, { start: { row, col }, end: { row, col } }));

  // Cells holding text (literal strings, table headers and text body cells): a
  // formula that only links to one of them shows text, so W4 stays silent.
  const textCells = new Set<string>();
  const key = (sheet: string, row: number, col: number) => `${sheet.toLowerCase()}!${row}:${col}`;
  for (const sheet of spec.sheets) {
    for (const c of sheet.cells) {
      const at = parseCellRef(c.ref);
      if (at && typeof c.value === "string") textCells.add(key(sheet.name, at.row, at.col));
    }
    for (const t of sheet.tables ?? []) {
      const at = parseCellRef(t.at);
      if (!at) continue;
      t.columns.forEach((_, k) => textCells.add(key(sheet.name, at.row, at.col + k)));
      t.rows.forEach((row, r) =>
        row.forEach((c, k) => {
          if (typeof c === "string") textCells.add(key(sheet.name, at.row + 1 + r, at.col + k));
        }),
      );
    }
  }
  const linksToText = (formula: string, ownSheet: string) => {
    if (!BARE_REF.test(formulaCode(formula))) return false;
    const [ref] = formulaRefs(formula, ownSheet);
    const { start, end } = ref?.range ?? {};
    return Boolean(ref && start && end && start.row === end.row && start.col === end.col && textCells.has(`${ref.sheet}!${start.row}:${start.col}`));
  };

  spec.sheets.forEach((sheet, si) => {
    const sp = `sheets[${si}]`;
    reviewCells(sheet, sp, styleOf, isRead, (formula) => linksToText(formula, sheet.name), warn);
    reviewTables(sheet, sp, warn);
    reviewLayout(sheet, sp, placeCharts(sheet, sheetSizes(sheet, named, spec.font?.size ?? TYPE_SCALE.workbook.body, spec.locale)).map((p) => p.box), warn);
  });
  out.push(...reviewChartData(spec));
  return out;
}

type Warn = (rule: string, path: string, message: string) => void;

function reviewCells(
  sheet: SheetSpec,
  sp: string,
  styleOf: (s: string | CellStyle | undefined) => CellStyle | undefined,
  isRead: (sheet: string, row: number, col: number) => boolean,
  linksToText: (formula: string) => boolean,
  warn: Warn,
) {
  const unmarked: string[] = [];
  const empty: string[] = [];
  sheet.cells.forEach((cell, ci) => {
    const path = `${sp}.cells[${ci}]`;
    if (cell.role === "input" && !cell.formula && !cell.placeholder && (cell.value === undefined || cell.value === null || cell.value === "")) empty.push(cell.ref);
    const numFmt = styleOf(cell.style)?.numFmt;
    if (cell.formula) {
      const literals = hardCodedLiterals(cell.formula);
      if (literals.length) {
        warn("W2", `${path}.formula`, `Formula hard-codes ${literals.join(", ")}; put each in a labelled input cell and refer to it`);
      }
      const textResult = /["&]/.test(cell.formula) || TEXT_RESULT.test(cell.formula) || linksToText(cell.formula);
      if (!numFmt && !textResult && cell.role !== "label" && cell.role !== "note") {
        warn("W4", path, `${cell.ref} computes a number but has no number format; set numFmt (money, %, #,##0)`);
      }
      return;
    }
    if (typeof cell.value !== "number") return;
    if ((cell.role === "calc" || cell.role === "total") && !isYear(cell.value)) {
      warn("W1", `${path}.value`, `${cell.ref} is a ${cell.role} cell holding a typed number; make it a formula over its inputs`);
    }
    if (!numFmt && !isYear(cell.value) && (Math.abs(cell.value) >= 1000 || !Number.isInteger(cell.value))) {
      warn("W4", path, `${cell.ref} holds ${cell.value} with no number format; set numFmt (money, %, #,##0)`);
    }
    const addr = parseCellRef(cell.ref);
    if (!cell.role && addr && isRead(sheet.name, addr.row, addr.col)) unmarked.push(cell.ref);
  });
  if (empty.length) {
    const list = empty.slice(0, 6).join(", ") + (empty.length > 6 ? ` and ${empty.length - 6} more` : "");
    warn("W3", `${sp}.cells`, `Input cells ${list} are empty, so every figure and chart built on them shows nothing; give each a value, or a stand-in marked placeholder: true`);
  }
  if (unmarked.length) {
    const list = unmarked.slice(0, 6).join(", ") + (unmarked.length > 6 ? ` and ${unmarked.length - 6} more` : "");
    warn("W3", `${sp}.cells`, `Formulas read ${list} but they have no role; mark them role "input"`);
  }
}

function reviewTables(sheet: SheetSpec, sp: string, warn: Warn) {
  (sheet.tables ?? []).forEach((t, ti) => {
    const tp = `${sp}.tables[${ti}]`;
    t.columns.forEach((col, k) => {
      const cells = t.rows.map((r) => r[k]);
      const formulas = cells.map((c, r) => [c, r] as const).filter(([c]) => c && typeof c === "object") as [{ formula: string }, number][];
      const numbers = cells.filter((c): c is number => typeof c === "number");
      const literalRows = formulas.filter(([c]) => hardCodedLiterals(c.formula).length > 0);
      if (literalRows.length) {
        const [first, r] = literalRows[0];
        const more = literalRows.length > 1 ? ` (and ${literalRows.length - 1} more rows)` : "";
        warn("W2", `${tp}.rows[${r}][${k}].formula`, `Formula hard-codes ${hardCodedLiterals(first.formula).join(", ")}${more}; put each in a labelled input cell and refer to it`);
      }
      if (col.role === "calc" && numbers.length > 0) {
        warn("W1", `${tp}.columns[${k}]`, `Column "${col.header}" is a calc column but ${numbers.length} rows hold typed numbers; use a formula in every row`);
      }
      if (col.numFmt) return;
      const numericFormulas = formulas.filter(([c]) => !/["&]/.test(c.formula) && !TEXT_RESULT.test(c.formula)).length;
      const filled = cells.filter((c) => c !== null && c !== undefined && c !== "");
      const allNumbers = numbers.length > 0 && numbers.length + formulas.length === filled.length;
      const plain = numbers.every((n) => Number.isInteger(n) && Math.abs(n) < 1000) || numbers.every(isYear);
      if (numericFormulas > 0 || (allNumbers && !plain)) {
        warn("W4", `${tp}.columns[${k}]`, `Column "${col.header}" holds numbers but has no numFmt; set one (money, %, #,##0)`);
      }
    });
  });
}

function reviewLayout(sheet: SheetSpec, sp: string, chartBoxes: readonly RangeAddress[], warn: Warn) {
  const tables = (sheet.tables ?? []).map((t, ti) => ({ path: `${sp}.tables[${ti}]`, t, range: tableRange(t) }));

  // W7: merges inside data, long tables without a frozen header.
  (sheet.merges ?? []).forEach((m, mi) => {
    const range = parseRangeRef(m);
    const hit = range && tables.find((x) => x.range && rangesOverlap(x.range, range));
    if (hit) warn("W7", `${sp}.merges[${mi}]`, `Merge ${m} lies inside ${hit.path}; merges only for titles, never inside data`);
  });
  for (const { path, t, range } of tables) {
    if (!range || t.rows.length <= 15) continue;
    if ((sheet.freeze?.rows ?? 0) < range.start.row + 1) {
      warn("W7", path, `Table has ${t.rows.length} rows and its header row is not frozen; set freeze.rows to ${range.start.row + 1}`);
    }
  }

  // W8: a title that states the point, a value-axis format, a place beside the data.
  const occupied: { path: string; range: RangeAddress }[] = [];
  for (const { path, range } of tables) if (range) occupied.push({ path, range });
  sheet.cells.forEach((c, ci) => {
    const a = parseCellRef(c.ref);
    if (a && (c.formula || (c.value !== undefined && c.value !== null && c.value !== ""))) {
      occupied.push({ path: `${sp}.cells[${ci}]`, range: { start: a, end: a } });
    }
  });
  const boxes: ChartBox[] = [];
  const hidden = hiddenColumns(sheet);
  (sheet.charts ?? []).forEach((chart, ki) => {
    const path = `${sp}.charts[${ki}]`;
    if (!chart.title?.trim()) warn("W8", `${path}.title`, "Chart has no title; give it one that states the point");
    if (!["pie", "doughnut"].includes(chart.type) && !chart.yAxis?.numFmt) {
      warn("W8", `${path}.yAxis`, "Chart value axis has no numFmt; set the format of the charted figures");
    }
    const box = chartBoxes[ki]!;
    const under = occupied.filter((o) => visiblyOverlap(o.range, box, hidden));
    const other = boxes.find((b) => visiblyOverlap(b.range, box, hidden));
    if (under.length) {
      warn("W8", `${path}.anchor`, `Chart at ${chart.anchor} covers ${under.length === 1 ? under[0].path : `${under.length} filled cells or tables`}; anchor it beside the data`);
    } else if (other) {
      warn("W8", `${path}.anchor`, `Chart overlaps ${other.path}; move one of them`);
    }
    boxes.push({ path, range: box });
  });
}

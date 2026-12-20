import type { SpecIssue } from "./common";
import { looksLikeDateText } from "./dates";
import {
  MAX_COLS,
  MAX_ROWS,
  type CellAddress,
  type RangeAddress,
  columnToIndex,
  formatCellRef,
  parseCellRef,
  parseQualifiedRange,
  parseRangeRef,
  rangeCellCount,
  rangesOverlap,
} from "./refs";
import { PER_UNIT_HEADER } from "./totals";
import type { WorkbookSpec } from "./workbook";

// Semantic checks a schema cannot express: cross-references between sheets,
// names and charts, overlapping blocks, and formula mistakes models make often
// (locale separators, localized function names, missing sheets). Errors block
// compilation and go back to the model; warnings are advice for the fix round.

/** Most cells one merge may cover. */
const MAX_MERGE_CELLS = 10_000;

/** Localized (HU) spellings of common functions; Excel files store English names. */
const LOCALIZED_FUNCTIONS: Record<string, string> = {
  SZUM: "SUM",
  ÁTLAG: "AVERAGE",
  HA: "IF",
  FKERES: "VLOOKUP",
  VKERES: "HLOOKUP",
  DARAB: "COUNT",
  DARAB2: "COUNTA",
  DARABTELI: "COUNTIF",
  SZUMHA: "SUMIF",
  KEREKÍTÉS: "ROUND",
  INDEX: "INDEX",
  HOL_VAN: "MATCH",
  "HOL.VAN": "MATCH",
  ÉS: "AND",
  VAGY: "OR",
  MA: "TODAY",
  ÖSSZEFŰZ: "CONCAT",
};

const GRID_END = `the last cell is ${formatCellRef({ row: MAX_ROWS - 1, col: MAX_COLS - 1 })}`;
const inGrid = ({ row, col }: CellAddress) => row < MAX_ROWS && col < MAX_COLS;

/**
 * Names Excel reads as a cell or as a logical value. The writer drops such a name,
 * and a table with it, without an error. `R2_sales` counts: it starts as an R1C1 reference.
 */
function nameProblem(name: string): string | null {
  if (/^(?:TRUE|FALSE)$/i.test(name)) return "reads as a logical value in Excel";
  const [, axis, digits] = /^([RC])(\d+)/i.exec(name) ?? [];
  const n = Number(digits);
  const startsAsR1C1 = axis !== undefined && n >= 1 && n <= (axis.toUpperCase() === "R" ? MAX_ROWS : MAX_COLS);
  return startsAsR1C1 || parseCellRef(name) || /^(?:R\d*(?:C\d*)?|C\d*)$/i.test(name) ? "looks like a cell reference" : null;
}

const TEXT_NUMBER_RE =
  /^[-+]?\d{1,3}(?:[  .]\d{3})+(?:,\d+)?\s*(?:Ft|HUF|EUR|€|Kč|CZK|%)?$|^[-+]?\d+(?:[.,]\d+)?\s*(?:Ft|HUF|EUR|€|Kč|CZK|%)$/;

export function checkWorkbookSpec(spec: WorkbookSpec): SpecIssue[] {
  const issues: SpecIssue[] = [];
  const err = (path: string, message: string) => issues.push({ path, severity: "error", message });
  const warn = (path: string, message: string) => issues.push({ path, severity: "warning", message });

  const sheetNames = new Map<string, number>();
  spec.sheets.forEach((sheet, i) => {
    const key = sheet.name.toLowerCase();
    if (sheetNames.has(key)) {
      err(`sheets[${i}].name`, `Duplicate sheet name "${sheet.name}" (names are case-insensitive)`);
    } else {
      sheetNames.set(key, i);
    }
  });
  const hasSheet = (name: string) => sheetNames.has(name.toLowerCase());
  const sheetList = () => spec.sheets.map((s) => `"${s.name}"`).join(", ");

  const styleIds = new Set((spec.styles ?? []).map((s) => s.id));
  const definedNames = new Set<string>();

  (spec.names ?? []).forEach((n, i) => {
    const path = `names[${i}]`;
    const key = n.name.toLowerCase();
    if (definedNames.has(key)) {
      err(`${path}.name`, `Duplicate defined name "${n.name}"`);
    }
    definedNames.add(key);
    const problem = nameProblem(n.name);
    if (problem) {
      const longer = `${n.name}_value`;
      err(`${path}.name`, `"${n.name}" ${problem}; pick a name that does not, such as "${nameProblem(longer) ? `Value_${n.name}` : longer}" or "Rate"`);
    }
    const target = parseQualifiedRange(n.ref);
    if (!target) {
      err(`${path}.ref`, `Cannot parse range "${n.ref}"`);
    } else if (!target.sheet) {
      err(`${path}.ref`, `Defined name targets must name their sheet, e.g. 'Sheet'!$B$3`);
    } else if (!hasSheet(target.sheet)) {
      err(`${path}.ref`, `Sheet "${target.sheet}" does not exist; the sheets are: ${sheetList()}`);
    }
  });

  // A table without a name is written as Table1, Table2, ... by its position in the workbook.
  const tables = spec.sheets.flatMap((sheet, si) => (sheet.tables ?? []).map((table, ti) => ({ name: table.name, path: `sheets[${si}].tables[${ti}]` })));
  const tableNames = new Map<string, string>(tables.flatMap((t, i) => (t.name ? [] : [[`table${i + 1}`, t.path] as const])));
  for (const { name, path } of tables) {
    if (!name) continue;
    const key = name.toLowerCase();
    const problem = nameProblem(name);
    const other = tableNames.get(key);
    if (problem) {
      err(`${path}.name`, `"${name}" ${problem}; pick another table name, such as "Table_${name}", and use it in the formulas too`);
    } else if (other) {
      err(`${path}.name`, `The table name "${name}" is already used by ${other} (names are case-insensitive)`);
    } else if (definedNames.has(key)) {
      err(`${path}.name`, `The table name "${name}" is already a defined name in names; give one of them another name`);
    }
    if (!other) tableNames.set(key, path);
  }

  const checkRange = (path: string, ref: string, ownSheet: string): QualifiedOk | null => {
    const r = parseQualifiedRange(ref);
    if (!r) {
      err(path, `Cannot parse range "${ref}"`);
      return null;
    }
    if (r.sheet && !hasSheet(r.sheet)) {
      const several = /,|;/.test(ref);
      const first = ref.split(/[,;]/)[0]!.trim();
      err(
        path,
        several
          ? `"${ref}" is several ranges; give one block per range, such as ${first}; for two rows use two series. The sheets are: ${sheetList()}`
          : `Sheet "${r.sheet}" does not exist; the sheets are: ${sheetList()}`,
      );
      return null;
    }
    return { ...r, sheet: r.sheet ?? ownSheet };
  };

  const checkOwnRange = (path: string, ref: string) => {
    if (!parseRangeRef(ref)) err(path, `Range "${ref}" is outside the sheet grid (${GRID_END})`);
  };

  const checkFormula = (path: string, raw: string) => {
    const formula = raw.startsWith("=") ? raw.slice(1) : raw;
    const code = stripStrings(formula);
    if (code === null) {
      err(path, "Unterminated string literal");
      return;
    }
    let depth = 0;
    for (const ch of code) {
      if (ch === "(") depth++;
      if (ch === ")") depth--;
      if (depth < 0) break;
    }
    if (depth !== 0) {
      err(path, "Unbalanced parentheses");
    }
    // Excel refuses a file whose formula stops after an operator ("=1+"); a percent sign may end one.
    if (!code.trim()) err(path, "The formula is empty");
    else if (/[-+*/^&=<>,(]\s*$/.test(code)) err(path, "The formula is incomplete: it ends with an operator");
    else if (/^\s*[*/^&=<>,)%]/.test(code)) err(path, "The formula is incomplete: it starts with an operator (write =1, not ==1)");
    if (code.replace(/'(?:[^']|'')*'/g, "''").includes("|")) err(path, 'The formula links to another program (a "|" outside quotes); Excel would ask to start it. Write the value instead');
    if (code.includes(";")) {
      err(path, "Use ',' between function arguments (file formulas are always en-US), not ';'");
    }
    for (const m of code.matchAll(/([A-Za-zÁÉÍÓÖŐÚÜŰáéíóöőúüű_][A-Za-z0-9ÁÉÍÓÖŐÚÜŰáéíóöőúüű_.]*)\s*\(/g)) {
      const fn = m[1].toUpperCase();
      const english = LOCALIZED_FUNCTIONS[fn];
      if (english && english !== fn) {
        err(path, `Use the English function name ${english}() instead of ${fn}()`);
      }
    }
    for (const m of code.matchAll(/(?:'((?:[^']|'')+)'|([A-Za-z_À-ɏ][A-Za-z0-9_.À-ɏ]*))!/g)) {
      const name = m[1] ? m[1].replaceAll("''", "'") : m[2];
      if (!hasSheet(name)) {
        err(path, `Formula refers to sheet "${name}", which does not exist; the sheets are: ${sheetList()} (quote a name with spaces: 'Cash flow'!B4)`);
      }
    }
  };

  spec.sheets.forEach((sheet, si) => {
    const sp = `sheets[${si}]`;
    const occupied: { path: string; range: RangeAddress }[] = [];
    const seenCells = new Map<string, number>();

    (sheet.columns ?? []).forEach((c, ci) => {
      if (columnToIndex(c.col.toUpperCase()) >= MAX_COLS) err(`${sp}.columns[${ci}].col`, `Column "${c.col}" is outside the sheet grid (${GRID_END})`);
    });

    sheet.cells.forEach((cell, ci) => {
      const path = `${sp}.cells[${ci}]`;
      const addr = parseCellRef(cell.ref);
      if (!addr) {
        err(`${path}.ref`, `Cell "${cell.ref}" is outside the sheet grid`);
        return;
      }
      const key = `${addr.row}:${addr.col}`;
      if (seenCells.has(key)) {
        err(`${path}.ref`, `Cell ${cell.ref} is defined twice (also cells[${seenCells.get(key)}])`);
      }
      seenCells.set(key, ci);
      if (typeof cell.style === "string" && !styleIds.has(cell.style)) {
        const known = [...styleIds];
        err(
          `${path}.style`,
          `Unknown style id "${cell.style}"; ${known.length ? `the defined ids are ${known.map((k) => `"${k}"`).join(", ")}` : "no styles are defined"}. Give the style inline instead: "style": { "bold": true }, or define { "id": "${cell.style}", ... } in styles`,
        );
      }
      if (cell.formula) {
        checkFormula(`${path}.formula`, cell.formula);
      }
      if (typeof cell.value === "string" && TEXT_NUMBER_RE.test(cell.value.trim())) {
        warn(`${path}.value`, `"${cell.value}" is a number stored as text; store the number and set numFmt`);
      }
      if (typeof cell.value === "string" && looksLikeDateText(cell.value)) {
        warn(`${path}.value`, `"${cell.value}" is a date stored as text; write it as an ISO "YYYY-MM-DD" string with a date numFmt`);
      }
    });

    (sheet.tables ?? []).forEach((table, ti) => {
      const path = `${sp}.tables[${ti}]`;
      const at = parseCellRef(table.at);
      if (!at) {
        err(`${path}.at`, `Cell "${table.at}" is outside the sheet grid`);
        return;
      }
      const height = 1 + table.rows.length + (table.totalsRow ? 1 : 0);
      const range: RangeAddress = {
        start: at,
        end: { row: at.row + height - 1, col: at.col + table.columns.length - 1 },
      };
      // A table without rows is written with one empty row.
      const written = 1 + Math.max(table.rows.length, 1) + (table.totalsRow ? 1 : 0);
      if (!inGrid({ row: at.row + written - 1, col: range.end.col })) {
        err(`${path}.at`, `A table of ${table.columns.length} columns and ${written} rows at ${table.at} runs outside the sheet grid (${GRID_END})`);
      }
      table.rows.forEach((row, ri) => {
        if (row.length !== table.columns.length) {
          err(`${path}.rows[${ri}]`, rowShapeMessage(row, table.columns.map((c) => c.header)));
        }
        row.forEach((c, ki) => {
          if (c && typeof c === "object") {
            checkFormula(`${path}.rows[${ri}][${ki}].formula`, c.formula);
            const bad = unknownColumns(c.formula, table.columns.map((col) => col.header));
            if (bad) err(`${path}.rows[${ri}][${ki}].formula`, `${bad.ref} names no column of table "${table.name ?? `Table ${ti + 1}`}"; write ${bad.fix} (columns: ${table.columns.map((col) => col.header).join(", ")})`);
          } else if (typeof c === "string" && TEXT_NUMBER_RE.test(c.trim())) {
            warn(`${path}.rows[${ri}][${ki}]`, `"${c}" is a number stored as text; store the number and set the column numFmt`);
          } else if (typeof c === "string" && looksLikeDateText(c)) {
            warn(`${path}.rows[${ri}][${ki}]`, `"${c}" is a date stored as text; write it as an ISO "YYYY-MM-DD" string and give the column a date numFmt`);
          }
        });
      });
      const headers = new Set<string>();
      table.columns.forEach((col, ki) => {
        if (table.totalsRow && col.total === "sum" && PER_UNIT_HEADER.test(col.header)) {
          warn(`${path}.columns[${ki}].total`, `The totals row sums "${col.header}", a price or rate per unit; that sum means nothing. Drop its total: a line amount is quantity x unit price (a formula column), and the total sums the amount column`);
        }
        const key = col.header.toLowerCase();
        if (headers.has(key)) {
          err(`${path}.columns[${ki}].header`, `Duplicate table header "${col.header}"`);
        }
        headers.add(key);
      });
      for (const [ci, cell] of sheet.cells.entries()) {
        const addr = parseCellRef(cell.ref);
        if (addr && rangesOverlap(range, { start: addr, end: addr })) {
          const span = `${formatCellRef(range.start)}:${formatCellRef(range.end)}`;
          const dataEnd = at.row + table.rows.length;
          const where = `table "${table.name ?? `Table ${ti + 1}`}" (${span}, header row ${at.row + 1}, data rows ${at.row + 2}-${dataEnd + 1})`;
          const header = addr.row === at.row ? table.columns[addr.col - at.col]?.header : undefined;
          if (header !== undefined && typeof cell.value === "string" && cell.value.trim().toLowerCase() === header.trim().toLowerCase()) {
            err(`${sp}.cells[${ci}].ref`, `Cell ${cell.ref} repeats the header "${header}" of ${where}; the table writes its own header row from columns[].header: delete this cell`);
          } else if (addr.row > at.row && addr.row <= dataEnd) {
            err(`${sp}.cells[${ci}].ref`, `Cell ${cell.ref} lies inside ${where}: put its value in ${path}.rows[${addr.row - at.row - 1}][${addr.col - at.col}], or move the cell below row ${range.end.row + 1}`);
          } else {
            err(`${sp}.cells[${ci}].ref`, `Cell ${cell.ref} lies inside ${where}: move the cell outside ${span}${addr.row === range.end.row && table.totalsRow ? " (the totals row is the table's own: totalsRow: true)" : ""}`);
          }
        }
      }
      occupied.push({ path, range });
    });

    for (let a = 0; a < occupied.length; a++) {
      for (let b = a + 1; b < occupied.length; b++) {
        if (rangesOverlap(occupied[a].range, occupied[b].range)) {
          err(occupied[b].path, `Overlaps ${occupied[a].path}`);
        }
      }
    }

    const merges: { path: string; range: RangeAddress }[] = [];
    (sheet.merges ?? []).forEach((m, mi) => {
      const path = `${sp}.merges[${mi}]`;
      const range = parseRangeRef(m);
      if (!range) {
        err(path, `Cannot parse range "${m}"`);
        return;
      }
      if (rangeCellCount(range) < 2) {
        err(path, "A merge needs at least two cells");
      } else if (rangeCellCount(range) > MAX_MERGE_CELLS) {
        // The writer fills every merged cell, so a merge over whole columns runs it out of memory.
        err(path, `A merge covers ${rangeCellCount(range)} cells; the limit is ${MAX_MERGE_CELLS}. Merge only the cells a heading spans`);
      }
      for (const prev of merges) {
        if (rangesOverlap(prev.range, range)) {
          err(path, `Overlaps ${prev.path}`);
        }
      }
      merges.push({ path, range });
    });

    (sheet.validations ?? []).forEach((v, vi) => {
      const path = `${sp}.validations[${vi}]`;
      checkOwnRange(`${path}.range`, v.range);
      if (v.type === "list" && !(v.values?.length || v.source)) {
        err(path, "A list validation needs values or a source range");
      }
      if (v.source && !definedNames.has(v.source.replace(/^=/, "").toLowerCase())) {
        checkRange(`${path}.source`, v.source, sheet.name);
      }
      if (v.min !== undefined && v.max !== undefined && v.min > v.max) {
        err(path, "min is greater than max");
      }
      if (v.values && v.values.join(",").length > 255) {
        err(`${path}.values`, "Inline list is longer than Excel's 255-character limit; use a source range");
      }
    });

    (sheet.conditionalFormats ?? []).forEach((cf, fi) => {
      checkOwnRange(`${sp}.conditionalFormats[${fi}].range`, cf.range);
      if (cf.rule.type === "formula") {
        checkFormula(`${sp}.conditionalFormats[${fi}].rule.formula`, cf.rule.formula);
      }
      if (cf.rule.type === "cellIs" && cf.rule.operator === "between" && cf.rule.value2 === undefined) {
        err(`${sp}.conditionalFormats[${fi}].rule`, "operator between needs value2");
      }
    });

    (sheet.charts ?? []).forEach((chart, ki) => {
      const path = `${sp}.charts[${ki}]`;
      const at = parseCellRef(chart.anchor);
      const [cols, rows] = [chart.widthCols ?? 8, chart.heightRows ?? 15];
      if (!at) {
        err(`${path}.anchor`, `Cell "${chart.anchor}" is outside the sheet grid (${GRID_END})`);
      } else if (!inGrid({ row: at.row + rows - 1, col: at.col + cols - 1 })) {
        err(`${path}.anchor`, `A chart of ${cols} columns and ${rows} rows at ${chart.anchor} runs outside the sheet grid (${GRID_END})`);
      }
      const cats = chart.categories ? checkRange(`${path}.categories`, chart.categories, sheet.name) : null;
      chart.series.forEach((s, i) => {
        const vals = checkRange(`${path}.series[${i}].values`, s.values, sheet.name);
        if (vals && cats && rangeCellCount(vals) !== rangeCellCount(cats)) {
          err(
            `${path}.series[${i}].values`,
            `Series has ${rangeCellCount(vals)} cells, categories have ${rangeCellCount(cats)}`,
          );
        }
      });
      if (chart.type === "scatter" && !chart.categories) {
        err(path, "A scatter chart needs categories: the range of x values the series are plotted against");
      }
      if ((chart.type === "pie" || chart.type === "doughnut") && chart.series.length > 1) {
        warn(`${path}.series`, `A ${chart.type} chart shows one series; the others are ignored`);
      }
      const round = chart.type === "pie" || chart.type === "doughnut" || chart.type === "scatter" || chart.type === "waterfall";
      if (round && chart.series.some((s) => s.type || s.secondaryAxis)) {
        warn(`${path}.series`, `A ${chart.type} chart cannot mix series types or use a second axis; series type and secondaryAxis are ignored`);
      }
      if (chart.type === "waterfall" && chart.series.length !== 1) {
        err(`${path}.series`, "A waterfall chart takes exactly one series: the start value, then the changes");
      }
      if (chart.series.length > 0 && chart.series.every((s) => s.secondaryAxis)) {
        err(`${path}.series`, "Every series is on the secondary axis; leave at least one on the primary axis");
      }
    });

    if (sheet.autofilter && !parseRangeRef(sheet.autofilter)) {
      err(`${sp}.autofilter`, `Cannot parse range "${sheet.autofilter}"`);
    }
    (sheet.sparklines ?? []).forEach((sl, i) => {
      const path = `${sp}.sparklines[${i}]`;
      if (!parseCellRef(sl.at)) err(`${path}.at`, `Cell "${sl.at}" is outside the sheet grid (${GRID_END})`);
      const r = checkRange(`${path}.range`, sl.range, sheet.name);
      if (r && r.start.row !== r.end.row && r.start.col !== r.end.col) {
        err(`${path}.range`, "A sparkline reads one row or one column, e.g. B2:M2");
      }
    });
    (sheet.tables ?? []).forEach((t, ti) => {
      if (t.rowsFrom) {
        err(`${sp}.tables[${ti}].rowsFrom`, `The rows of "${t.rowsFrom}" were not loaded; the caller (the create_workbook tool) loads rowsFrom before the build`);
      }
    });

    if (sheet.cells.length === 0 && !sheet.tables?.length && !sheet.charts?.length) {
      warn(sp, `Sheet "${sheet.name}" is empty`);
    }
  });

  return issues;
}

type QualifiedOk = RangeAddress & { sheet: string };

/** Removes "..." string literals (with "" escapes); null when one is unterminated. */
function stripStrings(formula: string): string | null {
  let out = "";
  let inString = false;
  for (let i = 0; i < formula.length; i++) {
    const ch = formula[i];
    if (inString) {
      if (ch === '"') {
        if (formula[i + 1] === '"') {
          i++;
        } else {
          inString = false;
        }
      }
      continue;
    }
    if (ch === '"') {
      inString = true;
      out += '""';
      continue;
    }
    out += ch;
  }
  return inString ? null : out;
}

/** A table row of the wrong length: the columns it must fill and the row padded or cut to them. */
export function rowShapeMessage(row: readonly unknown[], columns: readonly string[]): string {
  const fixed = columns.map((_, i) => (i < row.length ? row[i] : null));
  const example = JSON.stringify(fixed.map((v) => (v && typeof v === "object" ? "..." : v))).replace(/,/g, ", ");
  return `Row has ${row.length} cell${row.length === 1 ? "" : "s"}, the table has ${columns.length} columns (${columns.join(", ")}): give one value per column, null for an empty cell, e.g. ${example}`;
}

/**
 * The first `[@x]` / `[@[x]]` reference in a table formula whose column is
 * not a header of the table, with its fix: the closest header (it starts
 * with or contains the given name), written `[@[Header]]`.
 */
export function unknownColumns(formula: string, headers: readonly string[]): { ref: string; fix: string } | null {
  const norm = (h: string) => h.trim().toLowerCase();
  const known = new Set(headers.map(norm));
  // Text in quotes is a string, not a reference.
  for (const m of thisRowRefs(formula.replace(/"[^"]*"/g, '""'))) {
    const name = m.name.replace(/'(.)/g, "$1");
    if (known.has(norm(name))) continue;
    const want = norm(name);
    const near = headers.find((h) => norm(h).startsWith(want)) ?? headers.find((h) => norm(h).includes(want)) ?? headers[0] ?? name;
    return { ref: m.ref, fix: `[@[${near}]]` };
  }
  return null;
}

/**
 * The `[@x]` and `[@[x]]` references in a formula, left to right: the same
 * matches as /\[@(?:\[([^\]]+)\]|([^[\]]+))\]/g, found in linear time. The
 * formula comes from the model, so a quadratic scan (that regex on a long
 * run of `[@[`) must not be possible.
 */
export function* thisRowRefs(formula: string): Generator<{ ref: string; name: string }> {
  let i = 0;
  // Index of the first "]" at or after closeFrom; reused while starts stay before it.
  let close = -1;
  let closeFrom = -1;
  while ((i = formula.indexOf("[@", i)) !== -1) {
    const start = i;
    const body = start + 2;
    if (formula[body] === "[") {
      if (close < body + 1 || closeFrom > body + 1) {
        closeFrom = body + 1;
        close = formula.indexOf("]", closeFrom);
      }
      if (close === -1) return;
      if (close > body + 1 && formula[close + 1] === "]") {
        yield { ref: formula.slice(start, close + 2), name: formula.slice(body + 1, close) };
        i = close + 2;
        continue;
      }
      i = start + 1;
      continue;
    }
    let j = body;
    while (j < formula.length && formula[j] !== "[" && formula[j] !== "]") j++;
    if (j > body && formula[j] === "]") {
      yield { ref: formula.slice(start, j + 1), name: formula.slice(body, j) };
      i = j + 1;
      continue;
    }
    i = start + 1;
  }
}

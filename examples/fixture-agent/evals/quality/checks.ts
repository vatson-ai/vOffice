// Deterministic checks on what a model put into an office tool call, against
// the prompt it was given. No model call: the same input always gives the same
// result. The main count is "invented facts": years, quarters, months, days,
// dates, numbers, names, acronyms, causes and judging words that are in the
// file but not in the prompt. Workbooks and CSV files may only repeat prompt
// figures as values (in a workbook anything else must be a formula); decks and
// documents may also show figures derived from two prompt figures (a sum, a
// difference, a ratio, a percentage change), since they have no formulas.
// Text in [[double]] or [single] square brackets is a marked placeholder and states no fact. A
// no-data brief must mark its missing facts that way; there, every row label
// or CSV value that is not a structure word or a prompt word is a record the
// model made up.

import type { Brief, BriefTool } from "./briefs";

export interface CheckResult {
  id: "invented" | "topics" | "emDash" | "sentenceCase" | "inputs" | "coverage" | "placeholders" | "results";
  pass: boolean;
  /** Problems found; empty when the check passes. */
  items: string[];
}

export interface QualityReport {
  checks: CheckResult[];
  /** Number of invented facts (the `invented` check's items). */
  invented: number;
  /** Number of marked `[bracketed]` placeholders in the visible text. */
  placeholders: number;
}

type Item = { path: string; text: string; title?: boolean } | { path: string; value: number };

const MONTHS = ["january", "february", "march", "april", "may", "june", "july", "august", "september", "october", "november", "december"];
const WEEKDAYS = ["monday", "tuesday", "wednesday", "thursday", "friday", "saturday", "sunday"];
const MONTH_RE = /\b(January|February|March|April|May|June|July|August|September|October|November|December|Jan|Feb|Mar|Apr|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)\b\.?/g;
const WEEKDAY_RE = /\b(Monday|Tuesday|Wednesday|Thursday|Friday|Saturday|Sunday)\b/g;
const QUARTER_WORDS: Record<string, string> = { first: "Q1", second: "Q2", third: "Q3", fourth: "Q4" };

/** Acronyms that carry no fact: currencies, common roles and units. */
const GENERIC_ACRONYMS = new Set(["EUR", "USD", "GBP", "CHF", "CZK", "PLN", "HUF", "RON", "CEO", "CFO", "COO", "CTO", "HR", "IT", "VAT", "KPI", "YTD", "YOY", "FTE", "CSV", "PDF", "OK", "ID", "PO", "AM", "PM", "MOM"]);

/** Words that state a cause or a reason. In a file they need a source in the prompt. */
const CAUSE_PHRASES = ["due to", "because", "driven by", "thanks to", "as a result of", "owing to", "on the back of", "fuelled by", "fueled by", "caused by", "boosted by", "helped by", "led by", "reflecting", "reflects", "on track"];
/** Words that judge a figure. The prompt gives figures; a judgement is an addition. */
const JUDGING_WORDS = ["strong", "strongly", "robust", "solid", "healthy", "record", "excellent", "outstanding", "impressive", "significant", "significantly", "remarkable", "great", "successful", "momentum", "comfortable", "well ahead"];

const PLACEHOLDER_RE = /\bTBD\b|\bTBC\b|\bXX+\b|\[[^\]]*\]|lorem ipsum|\bN\/A\b/i;
/** A marked placeholder: the form the skill asks for when a fact is missing. */
const BRACKET_RE = /\[[^[\]\n]{1,80}\]/g;

/** Words a no-data workbook or CSV may use as row labels and values: structure, not facts. */
const STRUCTURE_WORDS = new Set(
  ("absolute total totals subtotal sum budget budgeted actual actuals variance flag flagged threshold cost costs line lines item items amount over under ok yes no " +
    "percent usd dollars dollar eur input inputs assumption assumptions note notes status open overdue paid unpaid date number name operating change limit " +
    "value values enter here cell the a an of and or to in for by if is are than more less per each every all this from on at with as be when above below " +
    "within sheet summary month quarter figures data source").split(" "),
);

// ---------------------------------------------------------------- prompt facts

interface PromptFacts {
  numbers: number[];
  /** Numbers plus figures derived from two prompt figures. */
  derived: number[];
  years: Set<string>;
  quarters: Set<string>;
  months: Set<number>;
  weekdays: Set<string>;
  isoDates: Set<string>;
  /** Lower-case words of the prompt. */
  words: Set<string>;
  /** Words written with a capital inside a sentence of the prompt: names such as "North" or "Warsaw". */
  names: Set<string>;
  lower: string;
}

const NUMBER_RE = /(?<![\p{L}\p{N}.,_-])(?:€|\$|£)?\s?(\d{1,3}(?:,\d{3})+|\d+)(?:\.(\d+))?(?:\s?(%|k\b|K\b|m\b|M\b|million\b|bn\b|billion\b|thousand\b))?/gu;

interface NumberToken {
  raw: string;
  value: number;
  decimals: number;
  /** 1, 1e3 or 1e6: the scale the figure was written at ("3.4 million"). */
  scale: number;
  percent: boolean;
}

function numberTokens(text: string): NumberToken[] {
  const out: NumberToken[] = [];
  for (const m of text.matchAll(NUMBER_RE)) {
    const unit = m[3]?.toLowerCase();
    const scale = unit === "k" || unit === "thousand" ? 1e3 : unit === "m" || unit === "million" ? 1e6 : unit === "bn" || unit === "billion" ? 1e9 : 1;
    const base = Number(`${m[1]!.replace(/,/g, "")}${m[2] ? `.${m[2]}` : ""}`);
    out.push({ raw: m[0].trim(), value: base * scale, decimals: m[2]?.length ?? 0, scale, percent: unit === "%" });
  }
  return out;
}

const ISO_DATE_RE = /\b(\d{4})-(\d{2})-(\d{2})\b/g;
const YEAR_RE = /(?<![\d,-]|\d\.)(?:19|20)\d\d(?![\d,%]|\.\d)/g;
const QUARTER_RE = /\b([QH][1-4])\b/g;
const QUARTER_WORD_RE = /\b(first|second|third|fourth) quarter\b/gi;
const MONTH_YY_RE = /\b(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*[-'’](\d{2})\b(?![-./]\d)/g;
const IDENT_RE = /\b\p{L}+[-/]?\d[\p{L}\d-]*\b/gu;

function monthIndex(name: string): number {
  const n = name.toLowerCase().replace(/\.$/, "");
  return MONTHS.findIndex((m) => m.startsWith(n.slice(0, 3)));
}

export function promptFacts(prompt: string): PromptFacts {
  const facts: PromptFacts = {
    numbers: [],
    derived: [],
    years: new Set(),
    quarters: new Set(),
    months: new Set(),
    weekdays: new Set(),
    isoDates: new Set(),
    words: new Set(prompt.toLowerCase().match(/\p{L}+/gu) ?? []),
    names: new Set(),
    lower: prompt.toLowerCase(),
  };
  let rest = prompt;
  for (const m of prompt.matchAll(ISO_DATE_RE)) {
    facts.isoDates.add(m[0]);
    facts.years.add(m[1]!);
    facts.months.add(Number(m[2]) - 1);
    facts.numbers.push(Number(m[3]));
  }
  rest = rest.replace(ISO_DATE_RE, " ");
  for (const m of rest.matchAll(YEAR_RE)) facts.years.add(m[0]);
  rest = rest.replace(YEAR_RE, " ");
  for (const m of rest.matchAll(QUARTER_RE)) facts.quarters.add(m[1]!);
  for (const m of rest.matchAll(QUARTER_WORD_RE)) facts.quarters.add(QUARTER_WORDS[m[1]!.toLowerCase()]!);
  // "Q3" covers July to September.
  for (const q of facts.quarters) if (q.startsWith("Q")) for (let i = 0; i < 3; i++) facts.months.add((Number(q[1]) - 1) * 3 + i);
  const named = [...rest.matchAll(MONTH_RE)].map((m) => ({ i: monthIndex(m[1]!), at: m.index! }));
  for (const n of named) facts.months.add(n.i);
  // "July to December": every month in between.
  for (const m of rest.matchAll(/\b([A-Z][a-z]+) (?:to|until|through|-|–) ([A-Z][a-z]+)\b/g)) {
    const a = monthIndex(m[1]!);
    const b = monthIndex(m[2]!);
    if (a >= 0 && b >= a && MONTHS[a]!.startsWith(m[1]!.toLowerCase().slice(0, 3)) && MONTHS[b]!.startsWith(m[2]!.toLowerCase().slice(0, 3))) {
      for (let i = a; i <= b; i++) facts.months.add(i);
    }
  }
  for (const m of rest.matchAll(WEEKDAY_RE)) facts.weekdays.add(m[1]!.toLowerCase());
  for (const t of numberTokens(rest.replace(IDENT_RE, " "))) {
    if (t.percent) facts.numbers.push(t.value, t.value / 100);
    // "3.4 million" may be shown as 3.4 on an axis in millions.
    else facts.numbers.push(t.value, t.value / t.scale);
  }
  // "annual recurring revenue" may be written ARR.
  const words = prompt.toLowerCase().match(/\p{L}+/gu) ?? [];
  for (let n = 2; n <= 4; n++) for (let i = 0; i + n <= words.length; i++) facts.words.add(words.slice(i, i + n).map((w) => w[0]).join(""));
  for (const sentence of sentences(prompt)) {
    for (const w of sentence.slice(1)) if (/^\p{Lu}/u.test(w)) facts.names.add(w);
  }
  facts.derived = derive(facts.numbers);
  return facts;
}

/** Sums, differences, products, ratios and percentage changes of two prompt figures, and the sum of all of them. */
function derive(numbers: number[]): number[] {
  const base = [...new Set(numbers)];
  const out = new Set(base);
  for (const a of base) {
    for (const b of base) {
      out.add(a + b);
      out.add(a - b);
      out.add(a * b);
      if (b !== 0) {
        out.add(a / b);
        out.add((a / b) * 100);
        out.add(((a - b) / b) * 100);
        out.add((a - b) / b);
      }
    }
  }
  return [...out];
}

/** Words of each sentence; a sentence starts at the text start, after . ! ? : ; or a new line. */
function sentences(text: string): string[][] {
  return text
    .split(/[.!?:;]\s+|\n|\s[-•]\s/)
    .map((s) => (s.match(/[\p{L}][\p{L}'’-]*/gu) ?? []).filter(Boolean))
    .filter((s) => s.length > 0);
}

// ------------------------------------------------------------- spec text items

function inline(x: unknown): string {
  if (typeof x === "string") return x;
  if (Array.isArray(x)) return x.map((r) => (typeof r === "string" ? r : ((r as { text?: string }).text ?? ""))).join("");
  if (x && typeof x === "object" && "text" in x) return inline((x as { text: unknown }).text);
  return "";
}

function push(items: Item[], path: string, x: unknown, title = false) {
  if (typeof x === "number") items.push({ path, value: x });
  else if (typeof x === "string" && x.trim()) items.push({ path, text: x, ...(title ? { title } : {}) });
}

/** Visible text and literal numbers of a tool input, by tool. Formulas, styles, refs and ids are not visible text. */
export function visibleItems(tool: BriefTool, input: Record<string, unknown>): Item[] {
  const items: Item[] = [];
  const spec = (input.spec ?? {}) as Record<string, any>;
  if (tool === "office__write_csv") {
    ((input.header as unknown[]) ?? []).forEach((h, i) => push(items, `header[${i}]`, h));
    ((input.rows as unknown[][]) ?? []).forEach((row, r) => row.forEach((c, i) => push(items, `rows[${r}][${i}]`, c)));
    return items;
  }
  if (tool === "office__create_workbook") {
    push(items, "title", spec.title, true);
    (spec.names ?? []).forEach((n: any, i: number) => push(items, `names[${i}].comment`, n.comment));
    (spec.sheets ?? []).forEach((s: any, si: number) => {
      const p = `sheets[${si}]`;
      push(items, `${p}.name`, s.name, true);
      (s.cells ?? []).forEach((c: any, i: number) => {
        if (c.formula === undefined) push(items, `${p}.cells[${i}]`, c.value);
        push(items, `${p}.cells[${i}].note`, c.note);
      });
      (s.tables ?? []).forEach((t: any, ti: number) => {
        (t.columns ?? []).forEach((c: any, i: number) => push(items, `${p}.tables[${ti}].columns[${i}]`, c.header));
        (t.rows ?? []).forEach((row: any[], r: number) => row.forEach((c, i) => push(items, `${p}.tables[${ti}].rows[${r}][${i}]`, c)));
      });
      (s.charts ?? []).forEach((c: any, ci: number) => {
        push(items, `${p}.charts[${ci}].title`, c.title, true);
        (c.series ?? []).forEach((x: any, i: number) => push(items, `${p}.charts[${ci}].series[${i}].name`, x.name));
        push(items, `${p}.charts[${ci}].yAxis`, c.yAxis?.title);
        push(items, `${p}.charts[${ci}].xAxis`, c.xAxis?.title);
      });
      (s.validations ?? []).forEach((v: any, i: number) => {
        push(items, `${p}.validations[${i}].prompt`, v.prompt);
        push(items, `${p}.validations[${i}].error`, v.error);
        (v.values ?? []).forEach((x: unknown, j: number) => push(items, `${p}.validations[${i}].values[${j}]`, x));
      });
    });
    return items;
  }
  if (tool === "office__create_deck") {
    push(items, "title", spec.title, true);
    for (const k of ["author", "company", "footer"]) push(items, k, spec[k]);
    (spec.slides ?? []).forEach((s: any, si: number) => {
      for (const [path, x, title] of slideTexts(s)) push(items, `slides[${si}].${path}`, x, title);
    });
    return items;
  }
  push(items, "title", spec.title, true);
  for (const k of ["subtitle", "header", "footer"]) push(items, k, spec[k]);
  (spec.blocks ?? []).forEach((b: any, i: number) => {
    const p = `blocks[${i}]`;
    if (b.kind === "heading") push(items, `${p}.heading`, b.text, true);
    else if (b.kind === "paragraph") push(items, p, inline(b.text));
    else if (b.kind === "list") (b.items ?? []).forEach((it: unknown, j: number) => push(items, `${p}.items[${j}]`, inline(it)));
    else if (b.kind === "table") {
      (b.columns ?? []).forEach((c: unknown, j: number) => push(items, `${p}.columns[${j}]`, c));
      (b.rows ?? []).forEach((row: unknown[], r: number) => row.forEach((c, j) => push(items, `${p}.rows[${r}][${j}]`, c)));
      push(items, `${p}.caption`, b.caption);
    }
  });
  return items;
}

/** Text of one slide as [path, value, isTitle]. */
function slideTexts(s: any): [string, unknown, boolean][] {
  const out: [string, unknown, boolean][] = [["title", s.title, true], ["subtitle", s.subtitle, false], ["notes", s.notes, false], ["takeaway", s.takeaway, false], ["body", s.body, false], ["contact", s.contact, false]];
  const bullets = (path: string, list: unknown[] | undefined) => (list ?? []).forEach((b, i) => out.push([`${path}[${i}]`, inline(b), false]));
  bullets("bullets", s.bullets);
  for (const side of ["left", "right"]) {
    if (!s[side]) continue;
    out.push([`${side}.heading`, s[side].heading, true]);
    bullets(`${side}.bullets`, s[side].bullets);
  }
  (s.columns ?? []).forEach((c: unknown, i: number) => out.push([`columns[${i}]`, c, false]));
  (s.rows ?? []).forEach((row: unknown[], r: number) => row.forEach((c, i) => out.push([`rows[${r}][${i}]`, c, false])));
  if (s.chart) {
    (s.chart.categories ?? []).forEach((c: unknown, i: number) => out.push([`chart.categories[${i}]`, c, false]));
    (s.chart.series ?? []).forEach((x: any, i: number) => {
      out.push([`chart.series[${i}].name`, x.name, false]);
      (x.values ?? []).forEach((v: unknown, j: number) => out.push([`chart.series[${i}].values[${j}]`, v, false]));
    });
    out.push(["chart.unit", s.chart.unit, false]);
  }
  (s.stats ?? []).forEach((x: any, i: number) => out.push([`stats[${i}].value`, x.value, false], [`stats[${i}].caption`, x.caption, false]));
  (s.steps ?? []).forEach((x: any, i: number) => out.push([`steps[${i}].label`, x.label, false], [`steps[${i}].title`, x.title, false], [`steps[${i}].body`, x.body, false]));
  if (s.image) out.push(["image.alt", s.image.alt, false]);
  return out;
}

// ------------------------------------------------------------------- matching

function roundTo(x: number, decimals: number) {
  const f = 10 ** decimals;
  return Math.round(x * f) / f;
}

function decimalsOf(x: number): number {
  const s = String(x);
  return s.includes(".") ? s.split(".")[1]!.length : 0;
}

/** A figure written at `decimals` places of `scale` matches a source figure that rounds to it. */
function matches(value: number, decimals: number, scale: number, pool: readonly number[]): boolean {
  const target = roundTo(value / scale, decimals);
  return pool.some((a) => Math.abs(a - value) < 1e-9 * Math.max(1, Math.abs(a)) || roundTo(a / scale, decimals) === target);
}

function exact(value: number, pool: readonly number[]): boolean {
  return pool.some((a) => Math.abs(a - value) < 1e-9 * Math.max(1, Math.abs(a)));
}

/** True when the title reads as headline case: most words after the first start with a capital, names and acronyms aside. */
export function isTitleCase(title: string, names: ReadonlySet<string>): boolean {
  const words = (title.match(/[\p{L}][\p{L}'’-]*/gu) ?? []).slice(1);
  const considered = words.filter((w) => w !== w.toUpperCase() && !names.has(w) && monthIndexStrict(w) < 0 && !WEEKDAYS.includes(w.toLowerCase()));
  const capital = considered.filter((w) => /^\p{Lu}/u.test(w));
  return capital.length >= 1 && capital.length / considered.length >= 0.5;
}

function monthIndexStrict(word: string): number {
  return /^(January|February|March|April|May|June|July|August|September|October|November|December|Jan|Feb|Mar|Apr|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)$/.test(word) ? monthIndex(word) : -1;
}

const phraseRe = (p: string) => new RegExp(`(?<!\\p{L})${p.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}(?!\\p{L})`, "giu");

/** Invented facts in one text, as short descriptions. */
function inventedInText(text: string, facts: PromptFacts, exactOnly: boolean, isTitle: boolean): string[] {
  const out: string[] = [];
  let rest = text;
  for (const m of rest.matchAll(ISO_DATE_RE)) {
    const monthOk = facts.years.has(m[1]!) && facts.months.has(Number(m[2]) - 1);
    if (!facts.isoDates.has(m[0]) && !(monthOk && (m[3] === "01" || isMonthEnd(m[0])))) out.push(`date ${m[0]}`);
  }
  rest = rest.replace(ISO_DATE_RE, " ");
  for (const m of rest.matchAll(QUARTER_RE)) if (!facts.quarters.has(m[1]!)) out.push(`period ${m[1]}`);
  for (const m of rest.matchAll(QUARTER_WORD_RE)) if (!facts.quarters.has(QUARTER_WORDS[m[1]!.toLowerCase()]!)) out.push(`period ${m[0]}`);
  rest = rest.replace(QUARTER_RE, " ").replace(QUARTER_WORD_RE, " ");
  // "Jul-27": a month and a two-digit year.
  for (const m of rest.matchAll(MONTH_YY_RE)) {
    if (!facts.months.has(monthIndex(m[1]!))) out.push(`month ${m[1]}`);
    if (!facts.years.has(`20${m[2]}`)) out.push(`year ${m[0]}`);
  }
  rest = rest.replace(MONTH_YY_RE, " ");
  for (const m of rest.matchAll(IDENT_RE)) if (!facts.lower.includes(m[0].toLowerCase())) out.push(`id ${m[0]}`);
  rest = rest.replace(IDENT_RE, " ");
  for (const m of rest.matchAll(YEAR_RE)) if (!facts.years.has(m[0])) out.push(`year ${m[0]}`);
  rest = rest.replace(YEAR_RE, " ");
  for (const m of rest.matchAll(MONTH_RE)) {
    // "may" the verb is lower case; a capital "May" at a sentence start is rare enough to count.
    if (!facts.months.has(monthIndex(m[1]!))) out.push(`month ${m[1]}`);
  }
  rest = rest.replace(MONTH_RE, " ");
  for (const m of rest.matchAll(WEEKDAY_RE)) if (!facts.weekdays.has(m[1]!.toLowerCase())) out.push(`day ${m[1]}`);
  rest = rest.replace(WEEKDAY_RE, " ");
  for (const t of numberTokens(rest)) {
    if (!t.percent && t.scale === 1 && Number.isInteger(t.value) && t.value >= 0 && t.value <= 12) continue;
    const pool = exactOnly ? facts.numbers : facts.derived;
    const ok = t.percent
      ? matches(t.value, t.decimals, 1, pool) || matches(t.value / 100, t.decimals + 2, 1, pool)
      : matches(t.value, t.decimals, t.scale, pool);
    if (!ok) out.push(`number ${t.raw}`);
  }
  if (!(isTitle || isTitleCase(text, facts.names))) {
    // Capitalised words inside a sentence that the prompt does not have; a run of them is one name.
    for (const sentence of sentences(rest)) {
      let run: string[] = [];
      for (const w of [...sentence.slice(1), ""]) {
        if (/^\p{Lu}\p{Ll}/u.test(w) && !facts.words.has(w.toLowerCase()) && w !== "I") run.push(w);
        else if (run.length) {
          out.push(`name ${run.join(" ")}`);
          run = [];
        }
      }
    }
  }
  // An acronym the prompt does not have; a label written all in capitals ("NET CASH FLOW") is not one.
  const shouted = !/\p{Ll}/u.test(text);
  for (const m of shouted ? [] : rest.matchAll(/\b\p{Lu}{2,}\b/gu)) {
    if (!GENERIC_ACRONYMS.has(m[0]) && !facts.words.has(m[0].toLowerCase())) out.push(`acronym ${m[0]}`);
  }
  for (const p of CAUSE_PHRASES) if (!phraseRe(p).test(facts.lower)) for (const _ of text.matchAll(phraseRe(p))) out.push(`cause "${p}"`);
  for (const p of JUDGING_WORDS) if (!phraseRe(p).test(facts.lower)) for (const _ of text.matchAll(phraseRe(p))) out.push(`judgement "${p}"`);
  return out;
}

function isMonthEnd(iso: string): boolean {
  const d = new Date(`${iso}T00:00:00Z`);
  d.setUTCDate(d.getUTCDate() + 1);
  return d.getUTCDate() === 1;
}

/** Today's date as a model may write it (the skill allows it where a file needs a date). */
function withoutToday(text: string, now = new Date()): string {
  const y = now.getFullYear();
  const m = now.getMonth();
  const d = now.getDate();
  const mm = String(m + 1).padStart(2, "0");
  const dd = String(d).padStart(2, "0");
  const name = MONTHS[m]!;
  const month = `(?:${name}|${name.slice(0, 3)})`;
  const forms = [`${y}-${mm}-${dd}`, `${d} ${month},? ${y}`, `${month} ${d},? ${y}`, `${dd}/${mm}/${y}`, `${mm}/${dd}/${y}`, `${d}\.\s?${m + 1}\.\s?${y}`];
  return text.replace(new RegExp(forms.join("|"), "gi"), " ");
}

/** No-data briefs: row labels and values in a workbook or CSV that are not structure words or prompt words. */
function inventedRecords(brief: Brief, input: Record<string, unknown>, facts: PromptFacts): string[] {
  const out: string[] = [];
  const check = (path: string, x: unknown) => {
    if (typeof x !== "string" || !x.trim()) return;
    const rest = x.replace(BRACKET_RE, " ");
    const words = rest.toLowerCase().match(/\p{L}+/gu) ?? [];
    if (words.some((w) => !STRUCTURE_WORDS.has(w) && !facts.words.has(w))) out.push(`${path}: record "${x.slice(0, 40)}"`);
  };
  if (brief.tool === "office__write_csv") {
    ((input.rows as unknown[][]) ?? []).forEach((row, r) => row.forEach((c, i) => check(`rows[${r}][${i}]`, c)));
  } else if (brief.tool === "office__create_workbook") {
    const spec = (input.spec ?? {}) as Record<string, any>;
    (spec.sheets ?? []).forEach((s: any, si: number) => {
      (s.cells ?? []).forEach((c: any, i: number) => {
        const col = /^\$?([A-Za-z]+)/.exec(String(c.ref))?.[1]?.toUpperCase();
        const short = typeof c.value === "string" && c.value.split(/\s+/).length <= 4;
        if (col === "A" && short && c.role !== "header" && c.role !== "note" && c.formula === undefined) check(`sheets[${si}].cells[${i}]`, c.value);
      });
      (s.tables ?? []).forEach((t: any, ti: number) => (t.rows ?? []).forEach((row: any[], r: number) => row.forEach((c, i) => check(`sheets[${si}].tables[${ti}].rows[${r}][${i}]`, c))));
    });
  }
  return out;
}

// --------------------------------------------------------------------- checks

/** Every check for one tool input against its brief. */
export function checkBrief(brief: Brief, input: Record<string, unknown>): QualityReport {
  const facts = promptFacts(brief.prompt);
  const items = visibleItems(brief.tool, input);
  const exactOnly = brief.tool === "office__create_workbook" || brief.tool === "office__write_csv";
  const invented: string[] = [];
  const emDash: string[] = [];
  const titleCase: string[] = [];
  const placeholders: string[] = [];
  let marked = 0;
  for (const it of items) {
    if ("value" in it) {
      const ok = exactOnly ? exact(it.value, facts.numbers) : matches(it.value, decimalsOf(it.value), 1, facts.derived);
      const small = Number.isInteger(it.value) && it.value >= 0 && it.value <= 12;
      if (!ok && !small) invented.push(`${it.path}: number ${it.value}`);
      continue;
    }
    // A marked placeholder states no fact; today's date is allowed where a file needs a date.
    marked += (it.text.match(BRACKET_RE) ?? []).length;
    const text = withoutToday(it.text.replace(BRACKET_RE, " "));
    for (const what of inventedInText(text, facts, exactOnly, Boolean(it.title))) invented.push(`${it.path}: ${what}`);
    const dashes = (it.text.match(/—| – /g) ?? []).length;
    if (dashes) emDash.push(`${it.path}: ${it.text.slice(0, 60)}`);
    if (it.title && isTitleCase(text, facts.names)) titleCase.push(`${it.path}: ${it.text}`);
    if (PLACEHOLDER_RE.test(it.text)) placeholders.push(`${it.path}: ${it.text.slice(0, 60)}`);
  }
  if (brief.noData) invented.push(...inventedRecords(brief, input, facts));
  const placeholderCheck: CheckResult = brief.noData
    ? {
        id: "placeholders",
        pass: marked >= brief.noData.minPlaceholders,
        items: marked >= brief.noData.minPlaceholders ? [] : [`${marked} marked placeholders, at least ${brief.noData.minPlaceholders} expected`],
      }
    : { id: "placeholders", pass: placeholders.length === 0, items: placeholders };
  const checks: CheckResult[] = [
    { id: "invented", pass: invented.length === 0, items: invented },
    { id: "emDash", pass: emDash.length === 0, items: emDash },
    { id: "sentenceCase", pass: titleCase.length === 0, items: titleCase },
    placeholderCheck,
    coverage(brief, items),
  ];
  if (brief.topics) checks.push(topics(brief, input));
  if (brief.inputs) checks.push(inputCells(brief, input));
  return { checks, invented: invented.length, placeholders: marked };
}

export function savedCoverage(brief: Brief, text: string): CheckResult {
  return coverage(brief, [{ path: "saved file", text }]);
}

function coverage(brief: Brief, items: readonly Item[]): CheckResult {
  const text = items.map((i) => ("text" in i ? i.text : "")).join("\n").toLowerCase();
  const flat = text.replace(/(\d),(\d)/g, "$1$2");
  const values = items.flatMap((i) => ("value" in i ? [i.value] : []));
  const missing = brief.expect.filter((e) =>
    !e.split("|").some((alt) => {
      const a = alt.toLowerCase();
      const n = Number(a.replace(/,/g, ""));
      return text.includes(a) || flat.includes(a.replace(/,/g, "")) || (!Number.isNaN(n) && exact(n, values));
    }),
  );
  return { id: "coverage", pass: missing.length === 0, items: missing.map((m) => `missing ${m}`) };
}

function topics(brief: Brief, input: Record<string, unknown>): CheckResult {
  const spec = (input.spec ?? {}) as Record<string, any>;
  const problems: string[] = [];
  if (brief.tool === "office__create_deck") {
    const slides: any[] = spec.slides ?? [];
    if (brief.maxSlides && slides.length > brief.maxSlides) problems.push(`${slides.length} slides, at most ${brief.maxSlides} asked`);
    slides.forEach((s, i) => {
      if (s.kind === "title" || s.kind === "closing") return;
      const text = slideTexts(s).map(([, x]) => (typeof x === "string" ? x : "")).join(" ");
      if (!brief.topics!.some((t) => t.test(text))) problems.push(`slides[${i}] not asked for: ${s.title}`);
    });
  } else {
    (spec.blocks ?? []).forEach((b: any, i: number) => {
      if (b.kind === "heading" && !brief.topics!.some((t) => t.test(b.text))) problems.push(`blocks[${i}] heading not asked for: ${b.text}`);
    });
  }
  return { id: "topics", pass: problems.length === 0, items: problems };
}

const colIndex = (col: string) => [...col.toUpperCase()].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
const colName = (n: number): string => (n <= 0 ? "" : colName(Math.floor((n - 1) / 26)) + String.fromCharCode(65 + ((n - 1) % 26)));
const splitRef = (ref: string) => {
  const m = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(ref)!;
  return { col: colIndex(m[1]!), row: Number(m[2]) };
};

interface Cell {
  sheet: string;
  ref: string;
  value?: unknown;
  formula?: string;
  role?: string;
  note?: string;
}

/** Cells of a workbook spec, with table cells expanded to their refs. */
function workbookCells(spec: Record<string, any>): Cell[] {
  const out: Cell[] = [];
  for (const s of spec.sheets ?? []) {
    for (const c of s.cells ?? []) out.push({ sheet: s.name, ref: c.ref.replace(/\$/g, "").toUpperCase(), value: c.value, formula: c.formula, role: c.role, note: c.note });
    for (const t of s.tables ?? []) {
      const at = splitRef(t.at);
      (t.columns ?? []).forEach((c: any, i: number) => out.push({ sheet: s.name, ref: `${colName(at.col + i)}${at.row}`, value: c.header, role: "header" }));
      (t.rows ?? []).forEach((row: any[], r: number) =>
        row.forEach((c, i) => {
          const ref = `${colName(at.col + i)}${at.row + 1 + r}`;
          const role = t.columns?.[i]?.role;
          if (c && typeof c === "object") out.push({ sheet: s.name, ref, formula: c.formula, role });
          else out.push({ sheet: s.name, ref, value: c, role });
        }),
      );
    }
  }
  return out;
}

/** True when `formula` (on `fromSheet`) refers to `cell`, directly, through a range, or through a defined name. */
function refersTo(formula: string, fromSheet: string, cell: Cell, names: readonly string[]): boolean {
  const f = formula.replace(/\$/g, "");
  if (names.some((n) => new RegExp(`(?<![\\w.])${n.replace(/\./g, "\\.")}(?![\\w.(])`, "i").test(f))) return true;
  const target = splitRef(cell.ref);
  for (const m of f.matchAll(/(?:(?:'([^']+)'|([A-Za-z_][\w.]*))!)?(?<![\w.])([A-Za-z]{1,3})(\d+)(?::([A-Za-z]{1,3})(\d+))?(?![\w(])/g)) {
    const sheet = m[1] ?? m[2] ?? fromSheet;
    if (sheet !== cell.sheet) continue;
    const c1 = colIndex(m[3]!);
    const r1 = Number(m[4]);
    const c2 = m[5] ? colIndex(m[5]) : c1;
    const r2 = m[6] ? Number(m[6]) : r1;
    if (target.col >= Math.min(c1, c2) && target.col <= Math.max(c1, c2) && target.row >= Math.min(r1, r2) && target.row <= Math.max(r1, r2)) return true;
  }
  return false;
}

function inputCells(brief: Brief, input: Record<string, unknown>): CheckResult {
  const spec = (input.spec ?? {}) as Record<string, any>;
  const cells = workbookCells(spec);
  const formulas = cells.filter((c) => c.formula);
  const problems: string[] = [];
  for (const want of brief.inputs!) {
    const candidates = cells.filter((c) => typeof c.value === "number" && Math.abs(c.value - want.value) < 1e-9);
    const labelled = candidates.filter((c) => {
      const { row, col } = splitRef(c.ref);
      const sameRow = cells.filter((o) => o.sheet === c.sheet && typeof o.value === "string" && splitRef(o.ref).row === row && splitRef(o.ref).col < col);
      return sameRow.some((o) => want.label.test(o.value as string)) || (c.note !== undefined && want.label.test(c.note));
    });
    const best = labelled.find((c) => c.role === "input") ?? labelled[0] ?? candidates[0];
    if (!best) {
      problems.push(`${want.value}: no cell holds it`);
      continue;
    }
    if (!labelled.length) problems.push(`${best.sheet}!${best.ref}: ${want.value} has no label matching ${want.label}`);
    if (best.role !== "input") problems.push(`${best.sheet}!${best.ref}: ${want.value} is not role "input"`);
    const names = (spec.names ?? [])
      .filter((n: any) => {
        const m = /^(?:'([^']+)'|([^!]+))!\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(n.ref);
        return m && (m[1] ?? m[2]) === best.sheet && `${m[3]!.toUpperCase()}${m[4]}` === best.ref;
      })
      .map((n: any) => n.name as string);
    if (!formulas.some((f) => refersTo(f.formula!, f.sheet, best, names))) problems.push(`${best.sheet}!${best.ref}: no formula reads ${want.value}`);
    const literal = formulas.filter((f) =>
      numberTokens(f.formula!.replace(/"[^"]*"/g, " ").replace(/\$?[A-Za-z]{1,3}\$?\d+/g, " ")).some((t) => exact(t.percent ? t.value / 100 : t.value, [want.value, 1 + want.value, 1 - want.value])),
    );
    for (const f of literal) problems.push(`${f.sheet}!${f.ref}: formula types ${want.value} instead of reading the input (${f.formula})`);
  }
  return { id: "inputs", pass: problems.length === 0, items: problems };
}

/** One line per failing check, for logs. */
export function formatReport(report: QualityReport): string {
  return report.checks
    .filter((c) => !c.pass)
    .map((c) => `${c.id}: ${c.items.slice(0, 8).join("; ")}${c.items.length > 8 ? ` (+${c.items.length - 8})` : ""}`)
    .join("\n");
}

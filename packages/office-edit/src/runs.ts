import { attr, decodeXml, escapeText, inner, startTag, type Splice, type XmlNode } from "./xml";

// Text replacement that keeps run formatting, for WordprocessingML (`w:`) and
// DrawingML (`a:`) paragraphs. A paragraph's text is the join of its runs;
// a match may span runs (Word splits text at spell checks, edits and
// bookmarks). The replacement takes the formatting of the run where the match
// starts; every other run keeps its own. Drawings and other objects inside runs
// are never matched or removed. A Word field counts as its result: the codes
// around it are not part of the text, and go only when the field goes.

export interface Dialect {
  kind: "w" | "a";
  /** Elements whose runs belong to the paragraph (hyperlinks, inserted text, ...). */
  containers: ReadonlySet<string>;
}

export const WORD: Dialect = {
  kind: "w",
  containers: new Set(["hyperlink", "ins", "smartTag", "customXml", "sdt", "sdtContent", "fldSimple", "moveTo", "dir", "bdo"]),
};

export const DRAWING: Dialect = { kind: "a", containers: new Set() };

/** An object in the text that is never matched. */
const OBJECT = "￼";

interface Item {
  node: XmlNode;
  /** Text, or `\t`/`\n` for tab and break, or OBJECT. */
  text: string;
  isText: boolean;
  /** Part of a field's code: no text of its own. */
  code?: boolean;
  /** The start or end tag of a field in the short form (`w:fldSimple`). */
  tag?: "begin" | "end";
}

interface Run {
  node: XmlNode;
  rPr?: XmlNode;
  items: Item[];
  /** Paragraph-level break (DrawingML `a:br`) or field: one item, not a run. */
  standalone?: boolean;
  /** Stands for a tag of a `w:fldSimple`, which a run of its own replaces only when the field goes. */
  tag?: boolean;
}

/** A Word field that begins and ends in the paragraph. */
interface Field {
  /** What the field does, e.g. `REF`. */
  type: string;
  /** The characters of its result. */
  start: number;
  end: number;
  first: { run: number; item: number };
  last: { run: number; item: number };
  codes: Item[];
}

/** Fields whose result a person writes: it can change and the field stays. Word calculates the others again. */
const WRITTEN = new Set(["HYPERLINK", "TOC", "FORMTEXT"]);
/** Fields whose saved result is only the page number of the last layout. */
const PAGE_NUMBERS = new Set(["PAGE", "NUMPAGES", "SECTION", "SECTIONPAGES", "PAGEREF"]);

export interface ParagraphText {
  text: string;
  runs: Run[];
  /** In the order they begin, so an outer field comes before the ones inside it. */
  fields: Field[];
  /** For each character: run index and item index and offset in the item. */
  at: { run: number; item: number; offset: number }[];
}

function runItems(xml: string, run: XmlNode, d: Dialect): { rPr?: XmlNode; items: Item[] } {
  let rPr: XmlNode | undefined;
  const items: Item[] = [];
  for (const c of run.children) {
    if (c.local === "rPr") rPr = c;
    else if (c.local === "t") items.push({ node: c, text: decodeXml(inner(xml, c)), isText: true });
    else if (d.kind === "w" && c.local === "tab") items.push({ node: c, text: "\t", isText: false });
    else if (d.kind === "w" && (c.local === "br" || c.local === "cr")) items.push({ node: c, text: "\n", isText: false });
    else if (d.kind === "w" && c.local === "noBreakHyphen") items.push({ node: c, text: "-", isText: false });
    else if (d.kind === "w" && c.local === "softHyphen") continue;
    else if (c.local === "delText" || c.local === "lastRenderedPageBreak") continue;
    else items.push({ node: c, text: OBJECT, isText: false });
  }
  return { rPr, items };
}

/** The start and end tag of a `w:fldSimple` as runs around its result. */
function simpleFieldTags(field: XmlNode): [Run, Run] {
  const data = field.children.find((c) => c.local === "fldData");
  const tagRun = (tag: "begin" | "end", start: number, end: number): Run => {
    const node: XmlNode = { ...field, start, openEnd: end, closeStart: end, end, children: [], parent: field };
    return { node, items: [{ node, text: "", isText: false, tag }], tag: true };
  };
  return [tagRun("begin", field.start, data?.end ?? field.openEnd), tagRun("end", field.closeStart, field.end)];
}

/** A tag of a `w:fldSimple` as the same codes in runs, the only form in which a tracked change can delete them. */
function longFieldCode(xml: string, item: Item): string {
  if (item.tag === "end") return '<w:r><w:fldChar w:fldCharType="end"/></w:r>';
  const field = item.node.parent!;
  const data = field.children.find((c) => c.local === "fldData");
  const flags = ["w:fldLock", "w:dirty"].map((name) => [name, attr(xml, field, name)]).filter(([, v]) => v !== undefined).map(([name, v]) => ` ${name}="${v}"`).join("");
  const begin = `<w:fldChar w:fldCharType="begin"${flags}${data ? `>${xml.slice(data.start, data.end)}</w:fldChar>` : "/>"}`;
  return `<w:r>${begin}</w:r><w:r><w:delInstrText xml:space="preserve">${escapeText(attr(xml, field, "w:instr") ?? "")}</w:delInstrText></w:r>${field.selfClosing ? "" : '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'}`;
}

/** Takes the codes of Word fields out of the text of `runs`; returns the fields that end where they began. */
function readFields(xml: string, runs: readonly Run[]): Field[] {
  const fields: Field[] = [];
  const open: { field: Field; code: string; inCode: boolean }[] = [];
  let pos = 0;
  runs.forEach((r, run) =>
    r.items.forEach((it, item) => {
      const type = it.tag ?? (it.node.local === "fldChar" ? attr(xml, it.node, "w:fldCharType") : undefined);
      if (type === "begin") {
        const code = it.tag ? (attr(xml, it.node.parent!, "w:instr") ?? "") : "";
        open.push({ field: { type: "", start: pos, end: pos, first: { run, item }, last: { run, item }, codes: [] }, code, inCode: !it.tag });
      }
      const top = open[open.length - 1];
      if (type !== undefined || it.node.local === "instrText" || open.some((f) => f.inCode)) {
        if (top && it.node.local === "instrText") top.code += decodeXml(inner(xml, it.node));
        it.code = true;
        it.text = "";
        it.isText = false;
        for (const f of open) f.field.codes.push(it);
      }
      if (top && type === "separate") {
        top.inCode = false;
        top.field.start = pos;
      }
      if (top && type === "end") {
        open.pop();
        fields.push({ ...top.field, type: top.code.trim().split(/\s+/)[0]!.toUpperCase(), start: top.inCode ? pos : top.field.start, end: pos, last: { run, item } });
      }
      pos += it.text.length;
    }),
  );
  return fields.sort((a, b) => a.first.run - b.first.run || a.first.item - b.first.item);
}

/** The runs of a paragraph and its text. Deleted text (tracked) is left out. */
export function paragraphText(xml: string, p: XmlNode, d: Dialect): ParagraphText {
  const runs: Run[] = [];
  const walk = (n: XmlNode) => {
    for (const c of n.children) {
      if (c.local === "r") {
        const { rPr, items } = runItems(xml, c, d);
        runs.push({ node: c, rPr, items });
      } else if (d.kind === "a" && c.local === "br") runs.push({ node: c, items: [{ node: c, text: "\n", isText: false }], standalone: true });
      else if (d.kind === "a" && c.local === "fld") runs.push({ node: c, items: [{ node: c, text: OBJECT, isText: false }], standalone: true });
      else if (c.local === "fldSimple" && d.containers.has(c.local)) {
        const [begin, end] = simpleFieldTags(c);
        runs.push(begin);
        walk(c);
        runs.push(end);
      } else if (d.containers.has(c.local)) walk(c);
    }
  };
  walk(p);
  const fields = d.kind === "w" ? readFields(xml, runs) : [];
  let text = "";
  const at: ParagraphText["at"] = [];
  runs.forEach((r, ri) =>
    r.items.forEach((it, ii) => {
      for (let o = 0; o < it.text.length; o++) at.push({ run: ri, item: ii, offset: o });
      text += it.text;
    }),
  );
  return { text, runs, fields, at };
}

export interface Match {
  start: number;
  end: number;
  replacement: string;
}

const isCalculated = (f: Field) => f.end > f.start && !WRITTEN.has(f.type);

/** The match lies in a page number, whose saved text says nothing about the page a reader sees. */
export function inPageNumber(para: ParagraphText, m: Match): boolean {
  return para.fields.some((f) => PAGE_NUMBERS.has(f.type) && m.start >= f.start && m.end <= f.end);
}

/** The runs that hold the characters from `start` to `end`, with the whole of a calculated field they touch. */
export function runsAround(para: ParagraphText, start: number, end: number): [XmlNode, XmlNode] {
  const field = (i: number) => para.fields.find((f) => isCalculated(f) && i >= f.start && i < f.end);
  const first = field(start)?.first ?? para.at[start]!;
  const last = field(end - 1)?.last ?? para.at[end - 1]!;
  return [para.runs[first.run]!.node, para.runs[last.run]!.node];
}

export interface TrackInfo {
  author: string;
  date: string;
  nextId: () => number;
}

export interface ReplaceOptions {
  track?: TrackInfo;
  /**
   * Changes the formatting of the run that receives the replacement (e.g. drop
   * a placeholder look). `around` is the formatting of the nearest text run
   * before it in the paragraph (else after it), or undefined when it has none.
   */
  restyle?: (rPr: string, around?: string) => string;
  /** The whole paragraph goes: take every field along, also one without a result. */
  deleteFields?: boolean;
  /** Called for each field that goes because its result was replaced or deleted. */
  onFieldLost?: (type: string, result: string) => void;
}

/** Finds matches of `find` in text; skips ones that would cut through an object. */
export function findAll(text: string, find: string | RegExp, replace: (m: RegExpExecArray) => string, matchCase = true): Match[] {
  const re = typeof find === "string" ? new RegExp(find.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"), matchCase ? "g" : "gi") : new RegExp(find.source, find.flags.includes("g") ? find.flags : `${find.flags}g`);
  const out: Match[] = [];
  for (let m = re.exec(text); m; m = re.exec(text)) {
    if (m[0].length === 0) {
      re.lastIndex++;
      continue;
    }
    if (m[0].includes(OBJECT)) continue;
    out.push({ start: m.index, end: m.index + m[0].length, replacement: replace(m) });
  }
  return out;
}

const attrsW = (t: TrackInfo) => `w:id="${t.nextId()}" w:author="${escapeText(t.author).replace(/"/g, "&quot;")}" w:date="${t.date}"`;

const WORD_CHAR = /[\p{L}\p{N}_]/u;

/**
 * A match cut down to the part that changes: text the match and its
 * replacement share at the start and the end stays as it is, in its own
 * formatting ("8:00 am" to "5:00 am" changes only the "8"). With `words`, the
 * changed part grows to whole words, as a reviewer expects in a redline.
 * Null when the replacement is the same text.
 */
export function narrowMatch(text: string, m: Match, words: boolean): Match | null {
  const old = text.slice(m.start, m.end);
  const rep = m.replacement;
  if (old === rep) return null;
  let p = 0;
  const max = Math.min(old.length, rep.length);
  while (p < max && old[p] === rep[p]) p++;
  let q = 0;
  while (q < max - p && old[old.length - 1 - q] === rep[rep.length - 1 - q]) q++;
  if (words) {
    while (p > 0 && (WORD_CHAR.test(old[p - 1]!) && (WORD_CHAR.test(old[p] ?? "") || WORD_CHAR.test(rep[p] ?? "")))) p--;
    while (q > 0 && (WORD_CHAR.test(old[old.length - q]!) && (WORD_CHAR.test(old[old.length - q - 1] ?? "") || WORD_CHAR.test(rep[rep.length - q - 1] ?? "")))) q--;
  }
  return { start: m.start + p, end: m.end - q, replacement: rep.slice(p, rep.length - q) };
}

/**
 * The changes that turn `old` into `next`, word by word, as matches on `old`:
 * kept words are not touched, so a redline marks only what changed. Null when
 * the texts share too little (`minKept` of the words) for that to read better
 * than one replacement.
 */
export function wordChanges(old: string, next: string, minKept = 0.4): Match[] | null {
  const tokens = (s: string) => s.match(/\s+|[\p{L}\p{N}_]+|[^\s\p{L}\p{N}_]/gu) ?? [];
  const a = tokens(old);
  const b = tokens(next);
  if (!a.length || a.length * b.length > 4_000_000) return null;
  // Longest common subsequence of tokens.
  const n = a.length;
  const m = b.length;
  const lcs: Uint32Array[] = Array.from({ length: n + 1 }, () => new Uint32Array(m + 1));
  for (let i = n - 1; i >= 0; i--) for (let j = m - 1; j >= 0; j--) lcs[i]![j] = a[i] === b[j] ? lcs[i + 1]![j + 1]! + 1 : Math.max(lcs[i + 1]![j]!, lcs[i]![j + 1]!);
  const keptWords = (() => {
    let k = 0;
    for (let i = 0, j = 0; i < n && j < m; ) {
      if (a[i] === b[j]) {
        if (/\S/.test(a[i]!)) k++;
        i++;
        j++;
      } else if (lcs[i + 1]![j]! >= lcs[i]![j + 1]!) i++;
      else j++;
    }
    return k;
  })();
  const words = a.filter((t) => /\S/.test(t)).length;
  if (words && keptWords / words < minKept) return null;
  const out: Match[] = [];
  let pos = 0;
  let cur: Match | null = null;
  let i = 0;
  let j = 0;
  const flush = () => {
    if (cur) out.push(cur);
    cur = null;
  };
  while (i < n || j < m) {
    if (i < n && j < m && a[i] === b[j]) {
      // A space between two changes joins them, so "a b" to "x y" is one change, not two.
      const joinable = cur && /^\s+$/.test(a[i]!) && i + 1 < n && j + 1 < m && a[i + 1] !== b[j + 1];
      if (joinable) {
        cur!.end += a[i]!.length;
        cur!.replacement += b[j]!;
      } else flush();
      pos += a[i]!.length;
      i++;
      j++;
    } else if (j < m && (i >= n || lcs[i]![j + 1]! >= lcs[i + 1]![j]!)) {
      cur ??= { start: pos, end: pos, replacement: "" };
      cur.replacement += b[j]!;
      j++;
    } else {
      cur ??= { start: pos, end: pos, replacement: "" };
      cur.end += a[i]!.length;
      pos += a[i]!.length;
      i++;
    }
  }
  flush();
  return out;
}

/** A match without the objects at its ends, which stay: new text goes next to them and takes no look from them. */
function withoutObjects(text: string, m: Match): Match {
  let { start, end } = m;
  while (end > start && text[end - 1] === OBJECT) end--;
  while (start < end && text[start] === OBJECT) start++;
  return { ...m, start, end };
}

/**
 * Matches grown to the whole result of each calculated field they change. Word
 * would calculate a half-changed result again and undo the edit, so such a
 * field is replaced by its new text.
 */
function growToFields(para: ParagraphText, matches: readonly Match[]): Match[] {
  let out = [...matches];
  const { text } = para;
  for (const f of para.fields.filter(isCalculated)) {
    const hits = out.filter((m) => {
      if (m.start < m.end) return m.start < f.end && m.end > f.start;
      // An insertion at the edge changes the result only when it continues its word ("2" to "21", not to "2(a)").
      if (m.start === f.end) return WORD_CHAR.test(text[f.end - 1]!) && WORD_CHAR.test(m.replacement[0] ?? "");
      if (m.start === f.start) return WORD_CHAR.test(text[f.start]!) && WORD_CHAR.test(m.replacement.at(-1) ?? "");
      return m.start > f.start && m.start < f.end;
    });
    if (!hits.length) continue;
    const start = Math.min(f.start, hits[0]!.start);
    const end = Math.max(f.end, hits[hits.length - 1]!.end);
    let replacement = "";
    let at = start;
    for (const m of hits) {
      replacement += text.slice(at, m.start) + m.replacement;
      at = m.end;
    }
    replacement += text.slice(at, end);
    out = [...out.filter((m) => !hits.includes(m)), { start, end, replacement: replacement.replaceAll(OBJECT, "") }].sort((a, b) => a.start - b.start);
  }
  return out;
}

/** A match as the word changes inside it, however few words stay. */
function shiftedChanges(text: string, m: Match): Match[] | null {
  return wordChanges(text.slice(m.start, m.end), m.replacement, 0)?.map((c) => ({ ...c, start: c.start + m.start, end: c.end + m.start })) ?? null;
}

/** Splices for the matches (sorted, not overlapping) in one paragraph. */
export function replaceInParagraph(xml: string, para: ParagraphText, matches: readonly Match[], d: Dialect, opts: ReplaceOptions = {}): Splice[] {
  const track = d.kind === "w" ? opts.track : undefined;
  // Text shared by a match and its replacement stays in place with its own formatting (not for placeholders, which change look).
  if (!opts.restyle) matches = matches.map((m) => narrowMatch(para.text, m, !!track)).filter((m): m is Match => m !== null);
  // Around a field, only the words that change: the field stays when its result does.
  if (!opts.restyle) matches = matches.flatMap((m) => (para.fields.some((f) => m.start < f.end && m.end > f.start) && shiftedChanges(para.text, m)) || [m]);
  matches = growToFields(para, matches.map((m) => withoutObjects(para.text, m)));
  if (!matches.length && !opts.deleteFields) return [];
  // Per character: deleted? Per run: insertions at a character offset.
  const deleted = new Uint8Array(para.text.length);
  const inserts = new Map<number, { item: number; offset: number; text: string; first: number }[]>();
  for (const m of matches) for (let i = m.start; i < m.end; i++) if (para.text[i] !== OBJECT) deleted[i] = 1;
  const lost = para.fields.filter((f) => {
    if (opts.deleteFields) return true;
    const result = [...deleted.subarray(f.start, f.end)].filter((_, i) => para.text[f.start + i] !== OBJECT);
    if (!result.length || result.includes(0)) return false;
    return !WRITTEN.has(f.type) || !matches.some((m) => m.replacement && m.start >= f.start && m.end <= f.end);
  });
  const lostCodes = new Set(lost.flatMap((f) => f.codes));
  if (!opts.deleteFields) for (const f of lost) opts.onFieldLost?.(f.type, para.text.slice(f.start, f.end));
  for (const m of matches) {
    if (!m.replacement) continue;
    // A pure insertion goes after the character before it (at the start: before the first one).
    if (m.start === m.end) {
      if (!para.text.length) continue;
      const after = m.start > 0;
      const edge = para.fields.find((f) => isCalculated(f) && m.start === (after ? f.end : 0) && (after || f.start === 0));
      if (edge) {
        const { run, item } = after ? edge.last : edge.first;
        inserts.set(run, [...(inserts.get(run) ?? []), { item, offset: after ? 1 : 0, text: m.replacement, first: para.at[after ? m.start - 1 : 0]!.run }]);
        continue;
      }
      const ch = para.at[after ? m.start - 1 : 0]!;
      const host = para.runs[ch.run]!.standalone ? findHostRun(para, { start: after ? m.start - 1 : 0, end: after ? m.start : 1, replacement: "" }) : ch;
      if (!host) continue;
      const list = inserts.get(host.run) ?? [];
      list.push({ item: host.item, offset: after && host === ch ? host.offset + 1 : host.offset, text: m.replacement, first: host.run });
      inserts.set(host.run, list);
      continue;
    }
    // Untracked: the new text goes where the match starts. Tracked: after the deleted text.
    const ended = track && lost.find((f) => f.end === m.end);
    const ch = ended ? { ...ended.last, offset: 0 } : track ? para.at[m.end - 1]! : para.at[m.start]!;
    const host = para.runs[ch.run]!.standalone ? findHostRun(para, m) : ch;
    if (!host) continue;
    const list = inserts.get(host.run) ?? [];
    list.push({ item: host.item, offset: track ? host.offset + 1 : host.offset, text: m.replacement, first: para.at[m.start]!.run });
    inserts.set(host.run, list);
  }
  const touched = new Set<number>([...inserts.keys()]);
  for (let i = 0; i < deleted.length; i++) if (deleted[i]) touched.add(para.at[i]!.run);
  para.runs.forEach((r, ri) => {
    if (r.items.some((it) => lostCodes.has(it))) touched.add(ri);
  });
  const splices: Splice[] = [];
  let charBase = 0;
  const bases: number[] = [];
  for (const r of para.runs) {
    bases.push(charBase);
    charBase += r.items.reduce((n, it) => n + it.text.length, 0);
  }
  for (const ri of [...touched].sort((a, b) => a - b)) {
    const run = para.runs[ri]!;
    if (run.standalone) {
      // A DrawingML break or field: removed when its character is deleted.
      if (deleted[bases[ri]!]) splices.push({ start: run.node.start, end: run.node.end, text: "" });
      continue;
    }
    splices.push({ start: run.node.start, end: run.node.end, text: renderRun(xml, para, ri, bases[ri]!, deleted, lostCodes, inserts.get(ri) ?? [], d, opts, track) });
  }
  return splices;
}

/** For a match that starts on a DrawingML break: the next real run in it. */
function findHostRun(para: ParagraphText, m: Match): { run: number; item: number; offset: number } | undefined {
  for (let i = m.start; i < m.end; i++) {
    const at = para.at[i]!;
    if (!para.runs[at.run]!.standalone) return at;
  }
  for (let ri = para.at[m.start]!.run - 1; ri >= 0; ri--) {
    const r = para.runs[ri]!;
    if (!r.standalone && r.items.length) {
      const item = r.items.length - 1;
      return { run: ri, item, offset: r.items[item]!.text.length };
    }
  }
  return undefined;
}

type Piece = { kind: "keep" | "del"; items: { item: Item; text: string }[] } | { kind: "ins"; text: string; first: number };

function renderRun(xml: string, para: ParagraphText, ri: number, base: number, deleted: Uint8Array, lostCodes: ReadonlySet<Item>, inserts: { item: number; offset: number; text: string; first: number }[], d: Dialect, opts: ReplaceOptions, track: TrackInfo | undefined): string {
  const run = para.runs[ri]!;
  const pieces: Piece[] = [];
  const push = (kind: "keep" | "del", item: Item, text: string) => {
    const last = pieces[pieces.length - 1];
    if (last && last.kind === kind) {
      const prev = last.items[last.items.length - 1];
      if (prev && prev.item === item) prev.text += text;
      else last.items.push({ item, text });
    } else pieces.push({ kind, items: [{ item, text }] });
  };
  let c = base;
  run.items.forEach((item, ii) => {
    if (item.code) {
      for (const ins of inserts) if (ins.item === ii && ins.offset === 0) pieces.push({ kind: "ins", text: ins.text, first: ins.first });
      push(lostCodes.has(item) ? "del" : "keep", item, "");
      for (const ins of inserts) if (ins.item === ii && ins.offset > 0) pieces.push({ kind: "ins", text: ins.text, first: ins.first });
      return;
    }
    for (let o = 0; o <= item.text.length; o++) {
      for (const ins of inserts) if (ins.item === ii && ins.offset === o) pieces.push({ kind: "ins", text: ins.text, first: ins.first });
      if (o === item.text.length) break;
      push(deleted[c] ? "del" : "keep", item, item.text[o]!);
      c++;
    }
  });
  const open = run.tag ? "<w:r>" : startTag(xml, run.node);
  const name = run.tag ? "w:r" : run.node.name;
  const p = d.kind;
  const rPrXml = run.rPr ? xml.slice(run.rPr.start, run.rPr.end) : "";
  const rPrFor = (first: number) => {
    const src = para.runs[first];
    const base = src && !src.standalone && src.rPr ? xml.slice(src.rPr.start, src.rPr.end) : rPrXml;
    return opts.restyle ? opts.restyle(base, aroundRPr(xml, para, first, deleted)) : base;
  };
  const textEl = (text: string, del: boolean) => {
    const tag = del ? "w:delText" : `${p}:t`;
    const space = d.kind === "w" ? ' xml:space="preserve"' : "";
    return `<${tag}${space}>${escapeText(text)}</${tag}>`;
  };
  const itemsXml = (items: { item: Item; text: string }[], del: boolean) =>
    items
      .map(({ item, text }) => {
        if (item.code) {
          const code = xml.slice(item.node.start, item.node.end);
          return del ? code.replace(/(<\/?w:)instrText\b/g, "$1delInstrText").replace(/(<\/?w:)t(?=[\s>/])/g, "$1delText") : code;
        }
        if (item.isText) return textEl(text, del);
        if (item.text === OBJECT) return xml.slice(item.node.start, item.node.end);
        return xml.slice(item.node.start, item.node.end).repeat(text.length);
      })
      .join("");
  const newText = (text: string) => {
    if (d.kind === "w") return text.split(/(\t|\n)/).map((s) => (s === "\t" ? "<w:tab/>" : s === "\n" ? "<w:br/>" : s ? textEl(s, false) : "")).join("");
    return textEl(text.replace(/\n/g, " "), false);
  };
  // Adjacent text elements of one run become one.
  const merge = (body: string) => body.replace(/<\/w:t><w:t xml:space="preserve">/g, "").replace(/<\/w:delText><w:delText xml:space="preserve">/g, "").replace(/<\/a:t><a:t>/g, "");
  const wrap = (rPr: string, body: string) => (body ? `${open}${rPr}${merge(body)}</${name}>` : "");

  if (run.tag) {
    return pieces
      .map((pc) => {
        if (pc.kind === "keep") return xml.slice(run.node.start, run.node.end);
        if (pc.kind === "del") return track ? `<w:del ${attrsW(track)}>${longFieldCode(xml, run.items[0]!)}</w:del>` : "";
        if (pc.kind !== "ins") return "";
        const body = wrap(rPrFor(pc.first), newText(pc.text));
        return track ? `<w:ins ${attrsW(track)}>${body}</w:ins>` : body;
      })
      .join("");
  }
  if (!track) {
    // One run: kept items and new text in order, the run's own formatting.
    let body = "";
    let restyled = false;
    for (const pc of pieces) {
      if (pc.kind === "keep") body += itemsXml(pc.items, false);
      else if (pc.kind === "ins") {
        body += newText(pc.text);
        restyled = true;
      }
    }
    const rPr = restyled ? rPrFor(ri) : rPrXml;
    // Text that keeps the old look and new text that does not: split the run.
    if (restyled && rPr !== rPrXml && pieces.some((pc) => pc.kind === "keep")) {
      return pieces.map((pc) => (pc.kind === "keep" ? wrap(rPrXml, itemsXml(pc.items, false)) : pc.kind === "ins" ? wrap(rPr, newText(pc.text)) : "")).join("");
    }
    return wrap(rPr, body);
  }
  return pieces
    .map((pc) => {
      if (pc.kind === "keep") return wrap(rPrXml, itemsXml(pc.items, false));
      if (pc.kind === "del") return `<w:del ${attrsW(track)}>${wrap(rPrXml, itemsXml(pc.items, true))}</w:del>`;
      if (pc.kind !== "ins") return "";
      return pc.text ? `<w:ins ${attrsW(track)}>${wrap(rPrFor(pc.first), newText(pc.text))}</w:ins>` : "";
    })
    .join("");
}

/**
 * The formatting of the text next to run `ri`: the nearest run before it (else
 * after it) that has text which stays and is not itself in the placeholder
 * look. Undefined when there is none.
 */
function aroundRPr(xml: string, para: ParagraphText, ri: number, deleted: Uint8Array): string | undefined {
  let base = 0;
  const starts = para.runs.map((r) => {
    const at = base;
    base += r.items.reduce((n, it) => n + it.text.length, 0);
    return at;
  });
  const usable = (i: number) => {
    const r = para.runs[i]!;
    if (r.standalone) return undefined;
    const length = r.items.reduce((n, it) => n + it.text.length, 0);
    let kept = false;
    for (let c = starts[i]!; c < starts[i]! + length && !kept; c++) kept = !deleted[c];
    if (!kept || !r.items.some((it) => it.isText)) return undefined;
    const rPr = r.rPr ? xml.slice(r.rPr.start, r.rPr.end) : "";
    return hasPlaceholderLook(rPr) ? undefined : rPr;
  };
  for (let i = ri - 1; i >= 0; i--) {
    const rPr = usable(i);
    if (rPr !== undefined) return rPr;
  }
  for (let i = ri + 1; i < para.runs.length; i++) {
    const rPr = usable(i);
    if (rPr !== undefined) return rPr;
  }
  return undefined;
}

/** Colours a placeholder is drawn in: the default look, the look on a dark fill, and the older highlight look. */
const PLACEHOLDER_COLORS = "A4161A|FFB4A9|9C0006";
const PLACEHOLDER_COLOR = new RegExp(`(?:w:val|val)="(?:${PLACEHOLDER_COLORS})"`, "i");

/** Run properties in a placeholder look: the placeholder colour, or a highlight. */
export function hasPlaceholderLook(rPr: string): boolean {
  return PLACEHOLDER_COLOR.test(rPr) || /<w:highlight\b|<a:highlight>/.test(rPr);
}

/**
 * Drops a placeholder look from run properties: the highlight, the
 * placeholder colour and the bold that comes with it. With `around` (the
 * formatting of the text next to it), a run in the placeholder colour takes
 * that formatting instead, so a filled value reads like the sentence it is in.
 */
export function unmarkPlaceholder(rPr: string, around?: string): string {
  const coloured = PLACEHOLDER_COLOR.test(rPr);
  if (coloured && around !== undefined) return around;
  let out = rPr
    .replace(/<w:highlight\b[^>]*\/>/g, "")
    .replace(/<a:highlight>[\s\S]*?<\/a:highlight>/g, "")
    .replace(new RegExp(`<w:color w:val="(?:${PLACEHOLDER_COLORS})"\\/>`, "gi"), "")
    .replace(new RegExp(`<a:solidFill><a:srgbClr val="(?:${PLACEHOLDER_COLORS})"\\/><\\/a:solidFill>`, "gi"), "");
  if (coloured) out = out.replace(/<w:b\/>|<w:bCs\/>/g, "").replace(/(<a:rPr\b[^>]*?)\s+b="1"/, "$1");
  // An rPr left empty is dropped.
  return out.replace(/^<w:rPr><\/w:rPr>$/, "").replace(/^<a:rPr><\/a:rPr>$/, "<a:rPr/>");
}

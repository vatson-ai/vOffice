import { EditError, nearest } from "../errors";
import { OfficePackage } from "../package";
import { paragraphText, runsAround, WORD, type TrackInfo } from "../runs";
import { trackMark } from "./blocks";
import { applySplices, attr, descendants, escapeAttr, escapeText, kid, kids, parseXml, path, type Splice, type XmlNode } from "../xml";

// Table rows and comments in a document the person gave: a row copied from
// the one it follows, so it keeps the table's borders, shading and fonts; a
// comment on a piece of text, as a reviewer leaves it in Word.

const COMMENTS_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments";
const COMMENTS_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml";
const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

const clean = (s: string) => s.replace(/\s+/g, " ").trim().toLowerCase();

function cellText(xml: string, tc: XmlNode): string {
  return descendants(tc, "p")
    .map((p) => paragraphText(xml, p, WORD).text)
    .join(" ");
}

/** A row without what belongs to it alone: the changes tracked on it and its paragraph ids. */
function withoutHistory(row: string): string {
  return row
    .replace(/<w:(trPr|tcPr|pPr|rPr|tblPr|tblPrEx|tblGrid|sectPr)Change\b(?:[^>]*\/>|[\s\S]*?<\/w:\1Change>)/g, "")
    .replace(/<w:(?:ins|del|moveFrom|moveTo|cellIns|cellDel|cellMerge)\b[^>]*\/>/g, "")
    .replace(/ w14:(?:paraId|textId)="[^"]*"/g, "");
}

/**
 * How a cell of the new row stands to the merged cells above it: `join`
 * continues them, `own` is a cell of its own.
 */
type Merge = "join" | "own";

/** A copy of row `tr` with each cell's text set to `values[i]`; each cell keeps its first paragraph's and first run's look. */
function rowCopy(source: string, tr: XmlNode, values: readonly (string | number | null)[], merges: readonly Merge[], lang: string, track?: TrackInfo): string {
  const fmt = new Intl.NumberFormat(lang, { maximumFractionDigits: 2 });
  const xml = withoutHistory(source.slice(tr.start, tr.end));
  const row = parseXml(xml).children[0]!;
  const splices: Splice[] = [];
  kids(row, "tc").forEach((tc, i) => {
    const v = values[i];
    const text = v === null || v === undefined ? "" : typeof v === "number" ? fmt.format(v) : v;
    const tcPr = kid(tc, "tcPr");
    const vMerge = tcPr && kid(tcPr, "vMerge");
    const join = merges[i] === "join" ? "<w:vMerge/>" : "";
    if (vMerge) splices.push({ start: vMerge.start, end: vMerge.end, text: join });
    else if (join) {
      // vMerge comes after these in the schema.
      const before = tcPr?.children.filter((c) => ["cnfStyle", "tcW", "gridSpan", "hMerge"].includes(c.local)).at(-1);
      if (tcPr && !tcPr.selfClosing) splices.push({ start: before?.end ?? tcPr.openEnd, end: before?.end ?? tcPr.openEnd, text: join });
      else splices.push({ start: tcPr?.start ?? tc.openEnd, end: tcPr?.end ?? tc.openEnd, text: `<w:tcPr>${join}</w:tcPr>` });
    }
    const paras = kids(tc, "p");
    const first = paras[0];
    if (!first) return;
    const pPr = kid(first, "pPr");
    const run = descendants(first, "r").find((r) => kid(r, "t"));
    const rPr = run ? kid(run, "rPr") : undefined;
    const rPrXml = rPr ? xml.slice(rPr.start, rPr.end) : "";
    let pPrXml = pPr ? xml.slice(pPr.start, pPr.end) : "";
    if (track) {
      const mark = trackMark(track, "ins");
      const look = pPr && kid(pPr, "rPr");
      if (look && !look.selfClosing) pPrXml = xml.slice(pPr.start, look.openEnd) + mark + xml.slice(look.openEnd, pPr.end);
      else pPrXml = `<w:pPr>${pPr ? pPr.children.filter((c) => c !== look).map((c) => xml.slice(c.start, c.end)).join("") : ""}<w:rPr>${mark}</w:rPr></w:pPr>`;
    }
    const r = text ? `<w:r>${rPrXml}<w:t xml:space="preserve">${escapeText(text)}</w:t></w:r>` : "";
    const runXml = r && track ? `<w:ins w:id="${track.nextId()}" w:author="${escapeAttr(track.author)}" w:date="${track.date}">${r}</w:ins>` : r;
    const p = `<w:p>${pPrXml}${runXml}</w:p>`;
    // The cell keeps its properties; its paragraphs become the one new paragraph.
    splices.push({ start: paras[0]!.start, end: paras[paras.length - 1]!.end, text: p });
  });
  // A copied header row is not a header; a tracked row is marked inserted, after its other properties.
  const trPr = kid(row, "trPr");
  const header = trPr && kid(trPr, "tblHeader");
  if (header) splices.push({ start: header.start, end: header.end, text: "" });
  if (track) {
    const mark = trackMark(track, "ins");
    const at = kid(row, "tblPrEx")?.end ?? row.openEnd;
    if (!trPr) splices.push({ start: at, end: at, text: `<w:trPr>${mark}</w:trPr>` });
    else if (trPr.selfClosing) splices.push({ start: trPr.start, end: trPr.end, text: `<w:trPr>${mark}</w:trPr>` });
    else splices.push({ start: trPr.closeStart, end: trPr.closeStart, text: mark });
  }
  return applySplices(xml, splices);
}

/** The cells of a row with the grid column each starts in. */
function gridCells(xml: string, tr: XmlNode): Map<number, XmlNode> {
  const num = (n: XmlNode | undefined, none: number) => Number((n && attr(xml, n, "w:val")) ?? none);
  let col = num(path(tr, "trPr", "gridBefore"), 0);
  const out = new Map<number, XmlNode>();
  for (const tc of kids(tr, "tc")) {
    out.set(col, tc);
    col += num(path(tc, "tcPr", "gridSpan"), 1);
  }
  return out;
}

/** The cell belongs to the merged cell above it. */
function continuesMerge(xml: string, tc: XmlNode | undefined): boolean {
  const m = tc && path(tc, "tcPr", "vMerge");
  return !!m && attr(xml, m, "w:val") !== "restart";
}

export interface AddRowOp {
  after: string;
  table?: string;
  values: (string | number | null)[];
}

/**
 * Adds a row after the row whose first cell reads `after`, in the table that
 * contains `table` when given. A first cell merged over several rows counts as
 * one: the new row goes under all of them, and joins them when its first value
 * is null.
 */
export function addTableRow(pkg: OfficePackage, doc: string, op: AddRowOp, lang: string, track?: TrackInfo): string {
  const xml = pkg.need(doc);
  const body = path(parseXml(xml), "document", "body");
  if (!body) throw new EditError("The document has no body");
  const tables = descendants(body, "tbl").filter((t) => !op.table || clean(cellsOf(xml, t).join(" ")).includes(clean(op.table)));
  if (!tables.length) throw new EditError(op.table ? `No table contains "${op.table}"` : "The document has no table");
  const want = clean(op.after);
  const hits: { tr: XmlNode; cols: number; rows: XmlNode[] }[] = [];
  const firsts: string[] = [];
  for (const t of tables) {
    const rows = kids(t, "tr");
    for (const tr of rows) {
      const first = kids(tr, "tc")[0];
      if (!first) continue;
      const text = cellText(xml, first);
      firsts.push(text.trim());
      if (clean(text) === want) hits.push({ tr, cols: kids(tr, "tc").length, rows });
    }
  }
  if (!hits.length) throw new EditError(`No table row starts with "${op.after}"`, nearest(op.after, firsts.filter(Boolean)));
  if (hits.length > 1) throw new EditError(`${hits.length} table rows start with "${op.after}"; give table (text in the table you mean)`);
  const { tr, cols, rows } = hits[0]!;
  if (op.values.length > cols) throw new EditError(`The row has ${cols} cells; ${op.values.length} values were given`);
  const cells = [...gridCells(xml, tr).keys()];
  const continued = (row: XmlNode | undefined, col: number) => !!row && continuesMerge(xml, gridCells(xml, row).get(col));
  const from = rows.indexOf(tr);
  let last = from;
  while (continued(rows[last + 1], cells[0]!)) last++;
  const merges = cells.map((col, i): Merge => {
    const empty = op.values[i] === undefined || op.values[i] === null || op.values[i] === "";
    if (continued(rows[last + 1], col)) {
      if (!empty) throw new EditError(`Cell ${i + 1} of the new row lies inside a cell that is merged over the rows around it; give null for it`);
      return "join";
    }
    return empty && continued(rows[last], col) ? "join" : "own";
  });
  const row = rowCopy(xml, tr, op.values, merges, lang, track);
  const at = rows[last]!.end;
  pkg.write(doc, xml.slice(0, at) + row + xml.slice(at));
  const under = last > from ? ` (under the ${last - from + 1} merged rows${merges[0] === "join" ? ", as one more of them" : ""})` : "";
  return `added a table row after ${JSON.stringify(op.after)}${under}: ${op.values.map((v) => (v === null ? "" : String(v))).join(" | ")}${track ? " as tracked change" : ""}`;
}

function cellsOf(xml: string, t: XmlNode): string[] {
  return descendants(t, "tc").map((tc) => cellText(xml, tc));
}

/** The comments part, made when the document has none. */
function commentsPart(pkg: OfficePackage, doc: string): string {
  const found = pkg.related(doc, "comments")[0]?.name;
  if (found) return found;
  const part = OfficePackage.resolve(doc, "comments.xml");
  pkg.write(part, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:comments xmlns:w="${W_NS}"></w:comments>`);
  pkg.addRel(doc, COMMENTS_TYPE, "comments.xml");
  pkg.addOverride(part, COMMENTS_CT);
  return part;
}

export interface AddCommentOp {
  on: string;
  text: string;
  author: string;
  initials?: string;
  occurrence: number;
}

/** Anchors a comment on the runs that hold `on` (the first paragraph where it occurs, or the nth occurrence). */
export function addComment(pkg: OfficePackage, doc: string, op: AddCommentOp, date: string): string {
  const xml = pkg.need(doc);
  const root = parseXml(xml);
  let seen = 0;
  const texts: string[] = [];
  for (const p of descendants(root, "p")) {
    const para = paragraphText(xml, p, WORD);
    texts.push(para.text);
    const lower = para.text.toLowerCase();
    const needle = op.on.toLowerCase();
    for (let at = lower.indexOf(needle); at >= 0; at = lower.indexOf(needle, at + 1)) {
      if (++seen !== op.occurrence) continue;
      const [first, last] = runsAround(para, at, at + needle.length);
      // A run inside a hyperlink or an insertion: the range goes around that container, so it stays well formed.
      const outer = (n: XmlNode): XmlNode => (n.parent && n.parent !== p && n.parent.local !== "p" ? outer(n.parent) : n);
      const a = outer(first);
      const z = outer(last);
      const part = commentsPart(pkg, doc);
      const cx = pkg.need(part);
      const ids = [...cx.matchAll(/<w:comment\b[^>]*\bw:id="(\d+)"/g), ...xml.matchAll(/<w:comment(?:RangeStart|Reference)\b[^>]*\bw:id="(\d+)"/g)].map((m) => Number(m[1]));
      const id = Math.max(-1, ...ids) + 1;
      const initials = op.initials ?? op.author.split(/\s+/).map((w) => w[0] ?? "").join("").slice(0, 9).toUpperCase();
      const paras = op.text
        .split(/\n+/)
        .map((line) => `<w:p><w:r><w:t xml:space="preserve">${escapeText(line)}</w:t></w:r></w:p>`)
        .join("");
      const comment = `<w:comment w:id="${id}" w:author="${escapeAttr(op.author)}" w:date="${date}" w:initials="${escapeAttr(initials)}">${paras}</w:comment>`;
      pkg.write(part, appendComment(cx, comment));
      const splices: Splice[] = [
        { start: a.start, end: a.start, text: `<w:commentRangeStart w:id="${id}"/>` },
        { start: z.end, end: z.end, text: `<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>` },
      ];
      pkg.write(doc, applySplices(xml, splices));
      return `comment by ${op.author} on ${JSON.stringify(op.on)}: ${JSON.stringify(op.text)}`;
    }
  }
  if (seen) throw new EditError(`"${op.on}" occurs ${seen} time${seen === 1 ? "" : "s"}; occurrence ${op.occurrence} does not exist`);
  throw new EditError(`No paragraph contains "${op.on}"`, nearest(op.on, texts));
}

export { attr };

/** comments.xml with one more comment at its end; an empty `<w:comments/>` is opened for it. */
function appendComment(xml: string, comment: string): string {
  const body = xml.trimEnd();
  if (body.endsWith("</w:comments>")) return `${body.slice(0, -"</w:comments>".length)}${comment}</w:comments>`;
  const at = body.lastIndexOf("<w:comments");
  if (at >= 0 && body.endsWith("/>") && body.indexOf(">", at) === body.length - 1) return `${body.slice(0, -2)}>${comment}</w:comments>`;
  return xml;
}

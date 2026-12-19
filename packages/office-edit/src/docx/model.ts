import { EditError, matchText, nearest, norm } from "../errors";
import type { OfficePackage } from "../package";
import type { ParagraphAnchor } from "../plan";
import { paragraphText, WORD } from "../runs";
import { attr, descendants, kid, parseXml, path, type XmlNode } from "../xml";

// The document body as blocks (paragraphs, tables, content controls), with
// heading levels from the styles part, so anchors can be found by heading
// text, contained text or paragraph number.

export interface Block {
  node: XmlNode;
  kind: "p" | "tbl" | "sdt" | "other";
  /** Heading level 1-9, or 0 for the Title style, undefined for body text. */
  level?: number;
  text: string;
  /** The paragraph carries a section break (`w:sectPr` in its properties). */
  sectionBreak: boolean;
}

export interface Body {
  xml: string;
  body: XmlNode;
  blocks: Block[];
  /** The final `w:sectPr`, which new content goes before. */
  sectPr?: XmlNode;
}

/** styleId -> heading level, following basedOn. */
export function headingLevels(pkg: OfficePackage, docPart: string): Map<string, number> {
  const part = pkg.related(docPart, "styles")[0]?.name;
  const xml = part ? pkg.text(part) : null;
  const out = new Map<string, number>();
  if (!xml) return out;
  const root = parseXml(xml);
  const raw = new Map<string, { level?: number; basedOn?: string }>();
  for (const s of descendants(root, "style")) {
    if (attr(xml, s, "w:type") !== "paragraph") continue;
    const id = attr(xml, s, "w:styleId") ?? "";
    const name = (() => {
      const n = kid(s, "name");
      return n ? (attr(xml, n, "w:val") ?? "") : "";
    })().toLowerCase();
    const outline = path(s, "pPr", "outlineLvl");
    let level: number | undefined;
    const m = /^heading (\d)$/.exec(name);
    if (m) level = Number(m[1]);
    else if (name === "title") level = 0;
    else if (outline) level = Number(attr(xml, outline, "w:val") ?? 9) + 1;
    const based = kid(s, "basedOn");
    raw.set(id, { level: level !== undefined && level <= 9 ? level : undefined, basedOn: based ? attr(xml, based, "w:val") : undefined });
  }
  const resolve = (id: string, depth = 0): number | undefined => {
    const s = raw.get(id);
    if (!s || depth > 10) return undefined;
    return s.level ?? (s.basedOn ? resolve(s.basedOn, depth + 1) : undefined);
  };
  for (const id of raw.keys()) {
    const l = resolve(id);
    if (l !== undefined) out.set(id, l);
  }
  return out;
}

/** The style id the document uses for a heading level (by style name), if any. */
export function headingStyleId(pkg: OfficePackage, docPart: string, level: number): string | undefined {
  const part = pkg.related(docPart, "styles")[0]?.name;
  const xml = part ? pkg.text(part) : null;
  if (!xml) return undefined;
  for (const s of descendants(parseXml(xml), "style")) {
    if (attr(xml, s, "w:type") !== "paragraph") continue;
    const n = kid(s, "name");
    if (n && (attr(xml, n, "w:val") ?? "").toLowerCase() === `heading ${level}`) return attr(xml, s, "w:styleId");
  }
  return undefined;
}

/** True when the styles part defines this paragraph or table style id. */
export function hasStyle(pkg: OfficePackage, docPart: string, id: string): boolean {
  const part = pkg.related(docPart, "styles")[0]?.name;
  const xml = part ? pkg.text(part) : null;
  return !!xml && xml.includes(`w:styleId="${id}"`);
}

function blockText(xml: string, n: XmlNode): string {
  if (n.local === "p") return paragraphText(xml, n, WORD).text;
  return descendants(n, "p")
    .map((p) => paragraphText(xml, p, WORD).text)
    .join(" ");
}

export function readBody(pkg: OfficePackage, docPart: string): Body {
  const xml = pkg.need(docPart);
  const root = parseXml(xml);
  const body = path(root, "document", "body");
  if (!body) throw new EditError("The document has no body");
  const levels = headingLevels(pkg, docPart);
  const blocks: Block[] = [];
  let sectPr: XmlNode | undefined;
  for (const n of body.children) {
    if (n.local === "sectPr") {
      sectPr = n;
      continue;
    }
    const kind = n.local === "p" ? "p" : n.local === "tbl" ? "tbl" : n.local === "sdt" ? "sdt" : "other";
    let level: number | undefined;
    let sectionBreak = false;
    if (kind === "p") {
      const pPr = kid(n, "pPr");
      const style = pPr && kid(pPr, "pStyle");
      const id = style ? attr(xml, style, "w:val") : undefined;
      if (id !== undefined) level = levels.get(id);
      const outline = pPr && kid(pPr, "outlineLvl");
      if (level === undefined && outline) {
        const v = Number(attr(xml, outline, "w:val"));
        if (v < 9) level = v + 1;
      }
      sectionBreak = !!(pPr && kid(pPr, "sectPr"));
    }
    blocks.push({ node: n, kind, level, text: kind === "other" ? "" : blockText(xml, n), sectionBreak });
  }
  return { xml, body, blocks, sectPr };
}

/** The block index an anchor points at. */
export function findBlock(b: Body, a: ParagraphAnchor): number {
  const nth = a.occurrence ?? 1;
  const pick = (hits: number[], what: string, pool: string[]) => {
    if (hits.length < nth) {
      if (hits.length) throw new EditError(`Only ${hits.length} match${hits.length === 1 ? "" : "es"} for ${what}; occurrence ${nth} does not exist`);
      throw new EditError(`No ${what} in the document`, nearest(a.heading ?? a.text ?? "", pool));
    }
    return hits[nth - 1]!;
  };
  if (a.index !== undefined) {
    const paras = b.blocks.map((x, i) => (x.kind === "p" ? i : -1)).filter((i) => i >= 0);
    if (a.index > paras.length) throw new EditError(`Paragraph ${a.index} does not exist; the body has ${paras.length} paragraphs`);
    return paras[a.index - 1]!;
  }
  if (a.heading !== undefined) {
    const heads = b.blocks.map((x, i) => ({ x, i })).filter(({ x }) => x.level !== undefined);
    const hits = matchText(a.heading, heads.map(({ x }) => x.text)).map((k) => heads[k]!.i);
    return pick(hits, `heading "${a.heading}"`, heads.map(({ x }) => x.text));
  }
  const want = norm(a.text!);
  const hits = b.blocks.map((x, i) => (norm(x.text).includes(want) ? i : -1)).filter((i) => i >= 0);
  return pick(hits, `paragraph with text "${a.text}"`, b.blocks.filter((x) => x.text.trim()).map((x) => x.text));
}

/** The blocks of a heading's section: [heading, end) where end is the next heading at the same or a higher level. */
export function sectionRange(b: Body, headingIndex: number): [number, number] {
  const level = b.blocks[headingIndex]!.level ?? 9;
  let end = headingIndex + 1;
  while (end < b.blocks.length) {
    const l = b.blocks[end]!.level;
    if (l !== undefined && l <= level) break;
    end++;
  }
  return [headingIndex, end];
}

export function isStandalonePageBreak(xml: string, p: XmlNode): boolean {
  if (p.name !== "w:p" || p.children.length !== 1) return false;
  const container = p.children[0]!;
  if (container.children.length !== 1) return false;
  const leaf = container.children[0]!;
  if (leaf.children.length) return false;
  if (container.name === "w:r" && leaf.name === "w:br") return attr(xml, leaf, "w:type") === "page";
  if (container.name !== "w:pPr" || leaf.name !== "w:pageBreakBefore") return false;
  const value = attr(xml, leaf, "w:val");
  return value === undefined || value === "1" || value === "true" || value === "on";
}

export function pageBreakCandidates(b: Body): { paragraphs: number[]; omitted: number } {
  const paragraphs: number[] = [];
  let index = 0;
  let omitted = 0;
  for (const block of b.blocks) {
    if (block.kind !== "p") continue;
    index++;
    if (!isStandalonePageBreak(b.xml, block.node)) continue;
    if (paragraphs.length < 3) paragraphs.push(index);
    else omitted++;
  }
  return { paragraphs, omitted };
}

export function outline(b: Body, max = 80): string[] {
  const out: string[] = [];
  let p = 0;
  for (const x of b.blocks) {
    if (x.kind === "p") p++;
    if (x.level !== undefined) out.push(`${"  ".repeat(Math.max(0, x.level - 1))}${x.level === 0 ? "Title" : `H${x.level}`} (paragraph ${p}): ${x.text.slice(0, 100)}`);
    if (out.length >= max) break;
  }
  const tables = b.blocks.filter((x) => x.kind === "tbl").length;
  out.push(`${p} paragraphs, ${tables} table${tables === 1 ? "" : "s"}`);
  return out;
}

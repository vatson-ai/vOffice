import { type DocumentSpec, inlineText, listItemParts } from "@vatsonai/office-spec";
import JSZip from "jszip";

// Word scorer for a compiled DocumentSpec: does the .docx use what Word users
// expect? Every heading block must be a paragraph with a real heading style
// (Heading1 to Heading3, defined in styles.xml), every list item a paragraph
// with Word numbering (numPr, defined in numbering.xml, decimal for numbered
// lists and bullet for bullet lists), and no paragraph may start with a typed
// "1." or "-" in place of numbering. Broken words are checked on the render.

export interface WordStructure {
  /** Heading blocks in the spec. */
  headings: number;
  /** Paragraphs styled Heading1..3 whose style exists in styles.xml. */
  styledHeadings: number;
  /** List items in the spec, by kind. */
  listItems: { number: number; bullet: number };
  /** Paragraphs with numbering, by the numbering format their list uses. */
  numbered: { number: number; bullet: number };
  /** Paragraphs that start with a typed list marker ("1.", "-", "•"). */
  typedMarkers: number;
}

const attr = (tag: string, name: string) => new RegExp(`\\b${name}="([^"]*)"`).exec(tag)?.[1];

/** The numbering format (`decimal`, `bullet`, ...) of level `ilvl` for each numId. */
function numberingFormats(numberingXml: string): (numId: string, ilvl: string) => string | undefined {
  const abstract = new Map<string, Map<string, string>>();
  for (const m of numberingXml.matchAll(/<w:abstractNum\b[^>]*w:abstractNumId="(\d+)"[^>]*>([\s\S]*?)<\/w:abstractNum>/g)) {
    const levels = new Map<string, string>();
    for (const l of m[2]!.matchAll(/<w:lvl\b[^>]*w:ilvl="(\d+)"[^>]*>([\s\S]*?)<\/w:lvl>/g)) {
      const fmt = /<w:numFmt\b[^>]*w:val="([^"]+)"/.exec(l[2]!)?.[1];
      if (fmt) levels.set(l[1]!, fmt);
    }
    abstract.set(m[1]!, levels);
  }
  const nums = new Map<string, string>();
  for (const m of numberingXml.matchAll(/<w:num\b[^>]*w:numId="(\d+)"[^>]*>([\s\S]*?)<\/w:num>/g)) {
    const a = /<w:abstractNumId\b[^>]*w:val="(\d+)"/.exec(m[2]!)?.[1];
    if (a) nums.set(m[1]!, a);
  }
  return (numId, ilvl) => abstract.get(nums.get(numId) ?? "")?.get(ilvl);
}

export async function wordStructure(docx: Uint8Array, spec: DocumentSpec): Promise<WordStructure> {
  const zip = await JSZip.loadAsync(docx);
  const doc = (await zip.file("word/document.xml")?.async("string")) ?? "";
  const styles = (await zip.file("word/styles.xml")?.async("string")) ?? "";
  const numbering = (await zip.file("word/numbering.xml")?.async("string")) ?? "";
  const defined = new Set([...styles.matchAll(/<w:style\b[^>]*w:styleId="([^"]+)"/g)].map((m) => m[1]!));
  const formatOf = numberingFormats(numbering);

  const out: WordStructure = { headings: 0, styledHeadings: 0, listItems: { number: 0, bullet: 0 }, numbered: { number: 0, bullet: 0 }, typedMarkers: 0 };
  for (const b of spec.blocks) {
    if (b.kind === "heading") out.headings++;
    // Clauses are decimal numbering: they count as numbered items.
    if (b.kind === "list") out.listItems[b.style === "bullet" ? "bullet" : "number"] += b.items.length;
  }
  for (const p of doc.matchAll(/<w:p\b[^>]*>([\s\S]*?)<\/w:p>/g)) {
    const body = p[1]!;
    const style = attr(/<w:pStyle\b[^>]*>/.exec(body)?.[0] ?? "", "w:val");
    if (style && /^Heading[1-3]$/.test(style) && defined.has(style)) out.styledHeadings++;
    const numPr = /<w:numPr>([\s\S]*?)<\/w:numPr>/.exec(body)?.[1];
    if (numPr) {
      const numId = attr(/<w:numId\b[^>]*>/.exec(numPr)?.[0] ?? "", "w:val") ?? "";
      const ilvl = attr(/<w:ilvl\b[^>]*>/.exec(numPr)?.[0] ?? "", "w:val") ?? "0";
      const fmt = formatOf(numId, ilvl);
      if (fmt === "bullet") out.numbered.bullet++;
      else if (fmt) out.numbered.number++;
    }
    const text = [...body.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g)].map((m) => m[1]).join("");
    if (/^\s*(\d+[.)]|[-•–*])\s/.test(text)) out.typedMarkers++;
  }
  return out;
}

/** Visible texts of a document spec as [path, text], for the prose counters and the broken-word scan. */
export function documentTexts(spec: DocumentSpec): [string, string][] {
  const out: [string, string][] = [["title", spec.title]];
  if (spec.subtitle) out.push(["subtitle", spec.subtitle]);
  spec.blocks.forEach((b, i) => {
    if (b.kind === "heading") out.push([`blocks[${i}].heading`, b.text]);
    else if (b.kind === "paragraph") out.push([`blocks[${i}]`, inlineText(b.text)]);
    else if (b.kind === "list") b.items.forEach((it, j) => out.push([`blocks[${i}].items[${j}]`, inlineText(listItemParts(it).text)]));
    else if (b.kind === "table") {
      b.columns.forEach((c, j) => out.push([`blocks[${i}].columns[${j}]`, c]));
      b.rows.forEach((row, r) => row.forEach((c, j) => typeof c === "string" && out.push([`blocks[${i}].rows[${r}][${j}]`, c])));
    }
  });
  return out;
}

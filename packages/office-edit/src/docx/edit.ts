import { EditError, nearest } from "../errors";
import { OfficePackage } from "../package";
import { DocumentEditPlanSchema, type DocumentEditOp, type DocumentEditPlanInput } from "../plan";
import { findAll, inPageNumber, paragraphText, replaceInParagraph, unmarkPlaceholder, WORD, wordChanges, type Match, type ParagraphText, type ReplaceOptions, type TrackInfo } from "../runs";
import { parsePlan, q, runOps, type EditOptions, type EditResult } from "../result";
import { applySplices, descendants, escapeAttr, kid, parseXml, path, startTag, type Splice, type XmlNode } from "../xml";
import { blocksXml, documentLang, listOf, textWidth, trackMark, type BlockContext } from "./blocks";
import { findBlock, isStandalonePageBreak, outline, pageBreakCandidates, readBody, sectionRange, type Body } from "./model";
import { addComment, addTableRow } from "./more";

// Document edits: find paragraphs by heading, text or number; replace text
// across split runs keeping each run's formatting; insert DocumentSpec blocks
// in the document's own styles; delete sections; fill placeholders. With
// `track`, every edit is a tracked change (w:ins / w:del) by that author.

/** Parts that hold text a person reads: body, headers, footers, notes. */
function textParts(pkg: OfficePackage, doc: string): string[] {
  const extra = ["header", "footer", "footnotes", "endnotes"].flatMap((k) => pkg.related(doc, k).map((r) => r.name));
  return [doc, ...new Set(extra)];
}

function depth(n: XmlNode): number {
  let d = 0;
  for (let p = n.parent; p; p = p.parent) d++;
  return d;
}

/**
 * Runs `matchesFor` on every paragraph of a part (deepest first, so a text box
 * inside a paragraph is edited before the paragraph around it) and applies the
 * replacements. Returns the number of replacements.
 */
function editParagraphs(
  pkg: OfficePackage,
  part: string,
  matchesFor: (para: ParagraphText) => Match[],
  opts: ReplaceOptions & { scope?: (root: XmlNode) => [number, number] } = {},
): number {
  let xml = pkg.need(part);
  const depths = [...new Set(descendants(parseXml(xml), "p").map(depth))].sort((a, b) => b - a);
  let count = 0;
  for (const d of depths) {
    const root = parseXml(xml);
    const bounds = opts.scope?.(root);
    const splices: Splice[] = [];
    for (const p of descendants(root, "p")) {
      if (depth(p) !== d) continue;
      if (bounds && (p.start < bounds[0] || p.end > bounds[1])) continue;
      const para = paragraphText(xml, p, WORD);
      const matches = matchesFor(para);
      if (!matches.length) continue;
      count += matches.length;
      splices.push(...replaceInParagraph(xml, para, matches, WORD, opts));
    }
    if (splices.length) xml = applySplices(xml, splices);
  }
  if (count) pkg.write(part, xml);
  return count;
}

/** Marks a paragraph as deleted in its properties; null when it is marked already. */
function markParagraphDeleted(xml: string, p: XmlNode, t: TrackInfo): Splice | null {
  const pPr = kid(p, "pPr");
  const mark = trackMark(t, "del");
  if (!pPr) return { start: p.openEnd, end: p.openEnd, text: `<w:pPr><w:rPr>${mark}</w:rPr></w:pPr>` };
  const rPr = kid(pPr, "rPr");
  if (rPr) {
    if (kid(rPr, "del")) return null;
    if (rPr.selfClosing) return { start: rPr.start, end: rPr.end, text: `<w:rPr>${mark}</w:rPr>` };
    // The schema wants the marks before the formatting, an insertion first.
    const at = kid(rPr, "ins")?.end ?? rPr.openEnd;
    return { start: at, end: at, text: mark };
  }
  // rPr comes after every other pPr child except sectPr and pPrChange.
  const later = pPr.children.find((c) => c.local === "sectPr" || c.local === "pPrChange");
  if (pPr.selfClosing) return { start: pPr.start, end: pPr.end, text: `${startTag(xml, pPr).replace(/\s*\/>$/, ">")}<w:rPr>${mark}</w:rPr></w:pPr>` };
  const at = later ? later.start : pPr.closeStart;
  return { start: at, end: at, text: `<w:rPr>${mark}</w:rPr>` };
}

/** Matches that cover a paragraph's text but not its objects (drawings, notes). */
function wholeText(text: string): Match[] {
  const out: Match[] = [];
  const re = /[^￼]+/g;
  for (let m = re.exec(text); m; m = re.exec(text)) out.push({ start: m.index, end: m.index + m[0].length, replacement: "" });
  return out;
}

/** Splices that delete a block: removed, or with `track` marked as deleted. */
function deleteBlock(xml: string, b: Body["blocks"][number], track: TrackInfo | undefined): Splice[] {
  const n = b.node;
  if (!track) {
    if (b.sectionBreak) {
      // Keep the section break: only the text goes.
      const pPr = kid(n, "pPr")!;
      return [{ start: n.start, end: n.end, text: `${startTag(xml, n)}${xml.slice(pPr.start, pPr.end)}</${n.name}>` }];
    }
    return [{ start: n.start, end: n.end, text: "" }];
  }
  const splices: Splice[] = [];
  const paras = n.local === "p" ? [n] : descendants(n, "p");
  for (const p of paras) {
    const para = paragraphText(xml, p, WORD);
    splices.push(...replaceInParagraph(xml, para, wholeText(para.text), WORD, { track, deleteFields: true }));
    const mark = markParagraphDeleted(xml, p, track);
    if (mark) splices.push(mark);
  }
  for (const tr of descendants(n, "tr")) {
    const trPr = kid(tr, "trPr");
    if (trPr && kid(trPr, "del")) continue;
    const mark = trackMark(track, "del");
    if (trPr && !trPr.selfClosing) {
      const at = kid(trPr, "trPrChange")?.start ?? trPr.closeStart;
      splices.push({ start: at, end: at, text: mark });
    } else if (trPr) splices.push({ start: trPr.start, end: trPr.end, text: `<w:trPr>${mark}</w:trPr>` });
    else {
      const first = tr.children.find((c) => c.local !== "tblPrEx");
      const at = first ? first.start : tr.closeStart;
      splices.push({ start: at, end: at, text: `<w:trPr>${mark}</w:trPr>` });
    }
  }
  return dedupe(splices);
}

/** Drops splices nested inside an earlier splice's range (a run edit and a pPr edit never overlap). */
function dedupe(splices: Splice[]): Splice[] {
  const sorted = [...splices].sort((a, b) => a.start - b.start || b.end - a.end);
  const out: Splice[] = [];
  let end = -1;
  for (const s of sorted) {
    if (s.start < end && s.end <= end && s.end > s.start) continue;
    out.push(s);
    end = Math.max(end, s.end);
  }
  return out;
}

const PLACEHOLDER_ANY = /\{\{\s*[^{}\n]{1,200}?\s*\}\}|\[\[[^[\]\n]{1,200}\]\]/g;

export async function editDocument(bytes: Uint8Array, plan: DocumentEditPlanInput | unknown, opts: EditOptions = {}): Promise<EditResult> {
  const parsed = parsePlan(DocumentEditPlanSchema, plan);
  if (!parsed.ok) return parsed;
  let pkg: OfficePackage;
  let doc: string;
  try {
    pkg = new OfficePackage(bytes);
    doc = pkg.mainPart();
    readBody(pkg, doc);
  } catch (err) {
    return { ok: false, error: `Not a readable .docx file: ${(err as Error).message}`, candidates: [] };
  }
  let nextId = Math.max(0, ...[...pkg.need(doc).matchAll(/\bw:id="(\d+)"/g)].map((m) => Number(m[1]))) + 1;
  const track: TrackInfo | undefined = parsed.plan.track
    ? { author: parsed.plan.track.author, date: parsed.plan.track.date ?? new Date().toISOString().replace(/\.\d+Z$/, "Z"), nextId: () => nextId++ }
    : undefined;
  const ctx = (): BlockContext => ({ pkg, docPart: doc, track, width: textWidth(pkg.need(doc)), lang: documentLang(pkg, doc) });
  const changes: string[] = [];
  const warnings: string[] = [];
  const onFieldLost = (type: string, result: string) => {
    warnings.push(`The edit replaced or removed the result of the field ${q(result)} (${type}), so the field is gone and no longer updates`);
  };

  const failed = await runOps(
    parsed.plan.ops,
    (op: DocumentEditOp) => {
      switch (op.op) {
        case "replace_text": {
          let left = op.all ? Infinity : 1;
          let count = 0;
          let parts = textParts(pkg, doc);
          let range: [number, number] | undefined;
          if (op.within) {
            const b = readBody(pkg, doc);
            range = sectionRange(b, findBlock(b, { heading: op.within, occurrence: 1 }));
            parts = [doc];
          }
          const scope = range
            ? (root: XmlNode): [number, number] => {
                const blocks = path(root, "document", "body")!.children.filter((c) => c.local !== "sectPr");
                return [blocks[range![0]]!.start, blocks[range![1] - 1]!.end];
              }
            : undefined;
          for (const part of parts) {
            if (left <= 0) break;
            count += editParagraphs(
              pkg,
              part,
              (para) => {
                if (left <= 0) return [];
                const found = findAll(para.text, op.find, () => op.replace, op.matchCase).filter((m) => !inPageNumber(para, m)).slice(0, left);
                left -= found.length;
                return found;
              },
              { track, scope, onFieldLost },
            );
          }
          if (!count) {
            const pool = readBody(pkg, doc).blocks.map((b) => b.text).filter(Boolean);
            throw new EditError(`Text ${q(op.find)} not found${op.within ? ` under heading ${q(op.within)}` : ""}`, nearest(op.find, pool));
          }
          return `replaced ${q(op.find)} with ${q(op.replace)} (${count}x)`;
        }
        case "fill_placeholders": {
          const lines: string[] = [];
          const missing: string[] = [];
          for (const [key, value] of Object.entries(op.values)) {
            const k = key.replace(/^\{\{|\}\}$|^\[\[?|\]\]?$/g, "").trim();
            const e = k.replace(/[.*+?^${}()|[\]\\]/g, "\\$&").replace(/\s+/g, "\\s+");
            const re = new RegExp(`\\{\\{\\s*${e}\\s*\\}\\}|\\[\\[\\s*${e}\\s*\\]\\]|\\[${e}\\]`, "gi");
            let n = 0;
            for (const part of textParts(pkg, doc)) n += editParagraphs(pkg, part, (para) => findAll(para.text, re, () => value), { track, restyle: unmarkPlaceholder, onFieldLost });
            if (n) lines.push(`${k} (${n}x)`);
            else missing.push(k);
          }
          if (!lines.length) {
            const left = textParts(pkg, doc).flatMap((part) => descendants(parseXml(pkg.need(part)), "p").flatMap((p) => paragraphText(pkg.need(part), p, WORD).text.match(PLACEHOLDER_ANY) ?? []));
            throw new EditError(`None of the placeholders ${missing.map((m) => q(m)).join(", ")} is in the document`, [...new Set(left)]);
          }
          if (missing.length) warnings.push(`Placeholders not found: ${missing.join(", ")}`);
          const remaining = new Set(textParts(pkg, doc).flatMap((part) => {
            const xml = pkg.need(part);
            return descendants(parseXml(xml), "p").flatMap((p) => paragraphText(xml, p, WORD).text.match(PLACEHOLDER_ANY) ?? []);
          }));
          if (remaining.size) warnings.push(`Placeholders still in the document: ${[...remaining].slice(0, 12).join(", ")}`);
          return `filled ${lines.join(", ")}`;
        }
        case "insert_blocks": {
          const b = readBody(pkg, doc);
          let at: number;
          let where: string;
          // The paragraphs on either side of the insert, nearest first: a list there is continued.
          let near: number[];
          if (!op.anchor) {
            at = b.sectPr ? b.sectPr.start : b.body.closeStart;
            where = "at the end";
            near = [b.blocks.length - 1];
          } else {
            const i = findBlock(b, op.anchor);
            const node = b.blocks[i]!.node;
            if (op.position === "before") {
              at = node.start;
              near = [i, i - 1];
            } else if (op.position === "after") {
              at = node.end;
              near = [i, i + 1];
            } else {
              if (b.blocks[i]!.level === undefined) throw new EditError("position section_end needs a heading anchor");
              const end = sectionRange(b, i)[1] - 1;
              at = b.blocks[end]!.node.end;
              near = [end];
            }
            where = `${op.position.replace("_", " ")} ${q(b.blocks[i]!.text)}`;
          }
          const listNeighbour = near.map((k) => b.blocks[k]).flatMap((blk) => (blk ? [listOf(pkg, doc, b.xml, blk.node)] : [])).find((l) => l !== undefined);
          let xml = blocksXml({ ...ctx(), listNeighbour }, op.blocks);
          const last = op.blocks[op.blocks.length - 1]!;
          if (last.kind === "table" && b.sectPr && at === b.sectPr.start) xml += "<w:p/>";
          const docXml = pkg.need(doc);
          pkg.write(doc, docXml.slice(0, at) + xml + docXml.slice(at));
          const kinds = op.blocks.map((x) => x.kind);
          return `inserted ${op.blocks.length} block${op.blocks.length === 1 ? "" : "s"} (${[...new Set(kinds)].join(", ")}) ${where}${track ? " as tracked changes" : ""}`;
        }
        case "delete_section": {
          const b = readBody(pkg, doc);
          const i = findBlock(b, { heading: op.heading, occurrence: op.occurrence });
          const [a, z] = sectionRange(b, i);
          const splices = b.blocks.slice(a, z).flatMap((blk) => deleteBlock(b.xml, blk, track));
          pkg.write(doc, applySplices(b.xml, splices));
          return `deleted section ${q(b.blocks[i]!.text)} (${z - a} block${z - a === 1 ? "" : "s"})${track ? " as tracked changes" : ""}`;
        }
        case "delete_paragraph": {
          const b = readBody(pkg, doc);
          const i = findBlock(b, op.anchor);
          pkg.write(doc, applySplices(b.xml, deleteBlock(b.xml, b.blocks[i]!, track)));
          return `deleted ${b.blocks[i]!.kind === "tbl" ? "table" : "paragraph"} ${q(b.blocks[i]!.text)}${track ? " as tracked change" : ""}`;
        }
        case "remove_page_break": {
          if (track) throw new EditError("remove_page_break requires a plan without track");
          const b = readBody(pkg, doc);
          const { node } = b.blocks[findBlock(b, { index: op.paragraph, occurrence: 1 })]!;
          if (!isStandalonePageBreak(b.xml, node)) {
            throw new EditError(`Paragraph ${op.paragraph} must contain only a standalone manual page break`, pageBreakCandidates(b).paragraphs.map((index) => `paragraph ${index}`));
          }
          pkg.write(doc, applySplices(b.xml, [{ start: node.start, end: node.end, text: "" }]));
          return `removed the standalone manual page break at paragraph ${op.paragraph}`;
        }
        case "add_table_row":
          return addTableRow(pkg, doc, op, documentLang(pkg, doc), track);
        case "add_comment": {
          const author = op.author ?? track?.author;
          if (!author) throw new EditError("Give the comment's author (or set track)");
          return addComment(pkg, doc, { ...op, author }, track?.date ?? new Date().toISOString().replace(/\.\d+Z$/, "Z"));
        }
        case "replace_paragraph": {
          const b = readBody(pkg, doc);
          const i = findBlock(b, op.anchor);
          const blk = b.blocks[i]!;
          if (blk.kind !== "p") throw new EditError(`The anchor is a ${blk.kind === "tbl" ? "table" : "content control"}, not a paragraph`);
          const xml = b.xml;
          const para = paragraphText(xml, blk.node, WORD);
          const first = para.runs.find((r) => !r.standalone && r.items.some((it) => it.isText));
          const rPr = first?.rPr ? xml.slice(first.rPr.start, first.rPr.end) : "";
          // Plain new text: only the words that change are replaced (and marked, when tracked); kept words keep their formatting.
          const plain = typeof op.text === "string" ? op.text : op.text.every((r) => typeof r === "string" || (r.bold === undefined && r.italic === undefined && Object.keys(r).length === 1)) ? op.text.map((r) => (typeof r === "string" ? r : r.text)).join("") : undefined;
          const changes = plain !== undefined && para.text.trim() ? wordChanges(para.text, plain) : null;
          if (changes) {
            pkg.write(doc, applySplices(xml, replaceInParagraph(xml, para, changes, WORD, { track, onFieldLost })));
            return `replaced paragraph ${q(blk.text)}${track ? ` as tracked change (${changes.length} change${changes.length === 1 ? "" : "s"} marked word by word)` : ""}`;
          }
          const splices = replaceInParagraph(xml, para, wholeText(para.text), WORD, { track, onFieldLost });
          const runs = (typeof op.text === "string" ? [op.text] : op.text).map((r) => {
            const run = typeof r === "string" ? { text: r } : r;
            let props = rPr.replace(/^<w:rPr\s*\/>$/, "").replace(/^<w:rPr>|<\/w:rPr>$/g, "");
            if ("bold" in run && run.bold !== undefined) props = props.replace(/<w:bCs?\b[^>]*\/>/g, "") + (run.bold ? "<w:b/><w:bCs/>" : "");
            if ("italic" in run && run.italic !== undefined) props = props.replace(/<w:iCs?\b[^>]*\/>/g, "") + (run.italic ? "<w:i/><w:iCs/>" : "");
            const r2 = `<w:r>${props ? `<w:rPr>${props}</w:rPr>` : ""}<w:t xml:space="preserve">${run.text.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")}</w:t></w:r>`;
            return track ? `<w:ins w:id="${track.nextId()}" w:author="${escapeAttr(track.author)}" w:date="${track.date}">${r2}</w:ins>` : r2;
          });
          splices.push({ start: blk.node.closeStart, end: blk.node.closeStart, text: runs.join("") });
          pkg.write(doc, applySplices(xml, splices));
          return `replaced paragraph ${q(blk.text)}${track ? " as tracked change" : ""}`;
        }
      }
    },
    changes,
  );
  if (failed) return failed;
  const saved = pkg.save();
  return { ok: true, dryRun: !!opts.dryRun, ...(opts.dryRun ? {} : { bytes: saved.bytes }), changes, parts: saved.changes, warnings };
}

/** Headings with their paragraph numbers, for anchors. */
export function outlineDocument(bytes: Uint8Array): string[] {
  const pkg = new OfficePackage(bytes);
  return outline(readBody(pkg, pkg.mainPart()));
}

export function documentPageBreakCandidates(bytes: Uint8Array): { paragraphs: number[]; omitted: number } {
  const pkg = new OfficePackage(bytes);
  return pageBreakCandidates(readBody(pkg, pkg.mainPart()));
}

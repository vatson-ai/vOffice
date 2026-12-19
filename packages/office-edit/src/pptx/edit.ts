import { EditError, nearest, norm } from "../errors";
import { OfficePackage } from "../package";
import { DeckEditPlanSchema, type DeckEditOp, type DeckEditPlanInput } from "../plan";
import { DRAWING, findAll, paragraphText, replaceInParagraph, unmarkPlaceholder } from "../runs";
import { parsePlan, q, runOps, type EditOptions, type EditResult } from "../result";
import { applySplices, descendants, escapeText, kid, kids, parseXml, startTag, withAttr, type Splice, type XmlNode } from "../xml";
import { updateChart } from "./chart";
import { Deck, findShape, type SlideInfo } from "./deck";
import { fitTextBox } from "./position";
import { addSlide, createNotes, deleteSlide, moveSlide } from "./slides";

// Deck edits: text in placeholders and shapes (formatting kept), slides added
// on the deck's own layouts, deleted or moved, and new data for native charts.

function notesPart(deck: Deck, slide: SlideInfo): string | undefined {
  return deck.pkg.related(slide.part, "notesSlide")[0]?.name;
}

/** Replaces text in every DrawingML paragraph of a part; returns the count. */
function replaceInPart(pkg: OfficePackage, part: string, find: string, replace: string, matchCase: boolean): number {
  const xml = pkg.need(part);
  const splices: Splice[] = [];
  let n = 0;
  for (const p of descendants(parseXml(xml), "p")) {
    if (!p.name.endsWith(":p") && p.name !== "p") continue;
    const para = paragraphText(xml, p, DRAWING);
    const matches = findAll(para.text, find, () => replace, matchCase);
    if (!matches.length) continue;
    n += matches.length;
    splices.push(...replaceInParagraph(xml, para, matches, DRAWING, { restyle: unmarkPlaceholder }));
  }
  if (n) pkg.write(part, applySplices(xml, splices));
  return n;
}

type NewPara = { text: string; level: number };

/** New paragraphs in a shape: each takes the properties of the old paragraph at its place (or the last one). */
function setShapeText(xml: string, txBody: XmlNode, paras: NewPara[]): Splice {
  const old = kids(txBody, "p");
  const keep = txBody.children.filter((c) => c.local === "bodyPr" || c.local === "lstStyle").map((c) => xml.slice(c.start, c.end));
  const out = paras.map((np, i) => {
    const tpl = old[Math.min(i, old.length - 1)];
    if (!tpl) return `<a:p><a:r><a:rPr lang="en-US" dirty="0"/><a:t>${escapeText(np.text)}</a:t></a:r></a:p>`;
    const pPr = kid(tpl, "pPr");
    let pPrXml = "";
    if (pPr) pPrXml = withAttr(startTag(xml, pPr), "lvl", np.level > 0 ? String(np.level) : undefined) + (pPr.selfClosing ? "" : xml.slice(pPr.openEnd, pPr.end));
    else if (np.level > 0) pPrXml = `<a:pPr lvl="${np.level}"/>`;
    const run = descendants(tpl, "r")[0];
    const rPr = run ? kid(run, "rPr") : undefined;
    const end = kid(tpl, "endParaRPr");
    const rPrXml = rPr ? unmarkPlaceholder(xml.slice(rPr.start, rPr.end)) : end ? xml.slice(end.start, end.end).replace(/<(\w+:)?endParaRPr\b/, "<$1rPr").replace(/<\/(\w+:)?endParaRPr>/, "</$1rPr>") : "";
    const runOpen = run ? startTag(xml, run) : "<a:r>";
    const endXml = end ? xml.slice(end.start, end.end) : "";
    const runs = np.text ? `${runOpen}${rPrXml}<a:t>${escapeText(np.text)}</a:t></a:r>` : "";
    return `<a:p>${pPrXml}${runs}${endXml}</a:p>`;
  });
  return { start: txBody.openEnd, end: txBody.closeStart, text: keep.join("") + out.join("") };
}

export async function editDeck(bytes: Uint8Array, plan: DeckEditPlanInput | unknown, opts: EditOptions = {}): Promise<EditResult> {
  const parsed = parsePlan(DeckEditPlanSchema, plan);
  if (!parsed.ok) return parsed;
  let deck: Deck;
  try {
    deck = new Deck(new OfficePackage(bytes));
    if (!deck.slides().length) throw new Error("no slides");
  } catch (err) {
    return { ok: false, error: `Not a readable .pptx file: ${(err as Error).message}`, candidates: [] };
  }
  const pkg = deck.pkg;
  const changes: string[] = [];
  const warnings: string[] = [];
  const failed = await runOps(
    parsed.plan.ops,
    async (op: DeckEditOp) => {
      switch (op.op) {
        case "replace_text": {
          const slides = op.slide !== undefined ? [deck.slide(op.slide)] : deck.slides();
          let n = 0;
          for (const s of slides) {
            n += replaceInPart(pkg, s.part, op.find, op.replace, op.matchCase);
            const notes = op.notes ? notesPart(deck, s) : undefined;
            if (notes) n += replaceInPart(pkg, notes, op.find, op.replace, op.matchCase);
          }
          if (!n) {
            const pool = slides.flatMap((s) => deck.shapes(s.part).shapes.map((x) => x.text)).filter(Boolean);
            throw new EditError(`Text ${q(op.find)} not found${op.slide !== undefined ? ` on slide ${slides[0]!.number}` : ""}`, nearest(op.find, pool));
          }
          return `replaced ${q(op.find)} with ${q(op.replace)} (${n}x)`;
        }
        case "set_text": {
          const slide = deck.slide(op.slide);
          const shape = findShape(deck, slide, op.shape);
          const paras: NewPara[] = (typeof op.text === "string" ? op.text.split("\n") : op.text).map((p) => (typeof p === "string" ? { text: p, level: 0 } : { text: p.text, level: p.level ?? 0 }));
          const xml = pkg.need(slide.part);
          const fresh = deck.shapes(slide.part).shapes.find((s) => s.node.start === shape.node.start)!;
          pkg.write(slide.part, applySplices(xml, [setShapeText(xml, fresh.txBody!, paras)]));
          return `slide ${slide.number}, ${shape.name || shape.ph}: ${q(shape.text || "(empty)")} -> ${q(paras.map((p) => p.text).join(" / "))}`;
        }
        case "fit_text_box":
          return fitTextBox(deck, deck.slide(op.slide), op.shapeId);
        case "add_slide": {
          const r = await addSlide(deck, op.slide, op.position, op.layout);
          if (op.slide.notes && !r.notes) warnings.push(`Slide ${r.number}: the deck has no notes master, so the notes were not added`);
          if (r.note) warnings.push(r.note);
          return `added ${op.slide.kind} slide ${q(op.slide.title)} as slide ${r.number} on layout ${q(r.layout)}`;
        }
        case "set_notes": {
          const slide = deck.slide(op.slide);
          const paras: NewPara[] = op.text.split("\n").map((t) => ({ text: t, level: 0 }));
          const existing = notesPart(deck, slide);
          if (existing) {
            const xml = pkg.need(existing);
            const body = descendants(parseXml(xml), "sp").find((sp) => /<p:ph\b[^>]*type="body"/.test(xml.slice(sp.start, sp.end)));
            const txBody = body ? kid(body, "txBody") : undefined;
            if (txBody) {
              pkg.write(existing, applySplices(xml, [setShapeText(xml, txBody, paras)]));
              return `slide ${slide.number}: speaker notes set`;
            }
          }
          if (!createNotes(deck, slide.part, op.text)) throw new EditError("The deck has no notes master, so speaker notes cannot be added");
          return `slide ${slide.number}: speaker notes added`;
        }
        case "set_table_cell": {
          const slide = deck.slide(op.slide);
          const xml = pkg.need(slide.part);
          const tables = descendants(parseXml(xml), "tbl");
          const tbl = tables[op.table - 1];
          if (!tbl) throw new EditError(`Slide ${slide.number} has ${tables.length} table${tables.length === 1 ? "" : "s"}; no table ${op.table}`);
          const rows = kids(tbl, "tr");
          const cellText = (tc: XmlNode) => descendants(tc, "t").map((t) => xml.slice(t.openEnd, t.closeStart)).join("").replace(/&(amp|lt|gt);/g, (_m, e: string) => (e === "amp" ? "&" : e === "lt" ? "<" : ">"));
          const norm2 = (t: string) => t.replace(/\s+/g, " ").trim().toLowerCase();
          const pick = <T,>(list: T[], key: number | string, text: (x: T) => string, what: string): number => {
            if (typeof key === "number") {
              if (key > list.length) throw new EditError(`The table has ${list.length} ${what}s; no ${what} ${key}`);
              return key - 1;
            }
            const i = list.findIndex((x) => norm2(text(x)) === norm2(key));
            if (i < 0) throw new EditError(`No ${what} ${q(key)} in the table`, nearest(key, list.map(text).filter(Boolean)));
            return i;
          };
          const r = pick(rows, op.row, (tr) => { const c = kids(tr, "tc")[0]; return c ? cellText(c) : ""; }, "row");
          const header = kids(rows[0]!, "tc");
          const c = pick(header, op.column, cellText, "column");
          const tc = kids(rows[r]!, "tc")[c];
          const txBody = tc ? kid(tc, "txBody") : undefined;
          if (!tc || !txBody) throw new EditError(`Row ${r + 1} has no cell ${c + 1} (a merged cell?)`);
          const before = cellText(tc);
          pkg.write(slide.part, applySplices(xml, [setShapeText(xml, txBody, [{ text: op.text, level: 0 }])]));
          return `slide ${slide.number}, table ${op.table}, row ${r + 1}, column ${c + 1}: ${q(before || "(empty)")} -> ${q(op.text)}`;
        }
        case "delete_slide": {
          const slide = deck.slide(op.slide);
          const title = deck.title(slide.part);
          const removed = deleteSlide(deck, slide);
          return `deleted slide ${slide.number} ${q(title)} (${removed.length} part${removed.length === 1 ? "" : "s"} removed)`;
        }
        case "move_slide": {
          const slide = deck.slide(op.slide);
          const to = moveSlide(deck, slide, op.to);
          return `moved slide ${slide.number} ${q(deck.title(slide.part))} to position ${to}`;
        }
        case "update_chart": {
          const slide = deck.slide(op.slide);
          const charts = deck.charts(slide.part);
          if (!charts.length) throw new EditError(`Slide ${slide.number} has no native chart`, deck.slides().filter((s) => deck.charts(s.part).length).map((s) => `${s.number}: ${deck.title(s.part)}`));
          const chart = typeof op.chart === "number" ? charts[op.chart - 1] : charts.find((c) => norm(c.title).includes(norm(op.chart as string)));
          if (!chart) throw new EditError(`Chart ${typeof op.chart === "number" ? op.chart : q(op.chart)} not found on slide ${slide.number}`, charts.map((c, i) => `${i + 1}: ${c.title || "(no title)"}`));
          const r = updateChart(pkg, chart.part, { categories: op.categories, series: op.series });
          if (!r.workbook) warnings.push(`Slide ${slide.number}: the chart has no embedded workbook; only the chart's own data was updated`);
          return `slide ${slide.number} chart: ${r.series} series x ${r.categories} categories${r.workbook ? ", embedded workbook updated" : ""}`;
        }
      }
    },
    changes,
  );
  if (failed) return failed;
  const saved = pkg.save();
  return { ok: true, dryRun: !!opts.dryRun, ...(opts.dryRun ? {} : { bytes: saved.bytes }), changes, parts: saved.changes, warnings };
}

/** Slides with layout, shapes and charts, for anchors. */
export function outlineDeck(bytes: Uint8Array): string[] {
  const deck = new Deck(new OfficePackage(bytes));
  const out: string[] = [];
  for (const s of deck.slides()) {
    const layout = deck.layoutOf(s.part);
    out.push(`Slide ${s.number}${layout ? ` [layout "${deck.layoutName(layout)}"]` : ""}: ${q(deck.title(s.part) || "(no title)")}`);
    for (const sh of deck.shapes(s.part).shapes.filter((x) => x.txBody && x.text.trim())) out.push(`  ${sh.name}${sh.ph ? ` (${sh.ph})` : ""}: ${q(sh.text.replace(/\n/g, " / "), 70)}`);
    for (const c of deck.charts(s.part)) {
      const cx = chartSummary(deck, c.part);
      out.push(`  chart${c.title ? ` ${q(c.title)}` : ""}: ${cx}`);
    }
  }
  out.push(`Layouts: ${deck.layouts().map((l) => l.name).join(", ")}`);
  return out;
}

function chartSummary(deck: Deck, part: string): string {
  const xml = deck.pkg.need(part);
  const root = parseXml(xml);
  const sers = descendants(root, "ser");
  // Cached points of a cat, val or tx element: what the chart shows now.
  const pts = (n: XmlNode | undefined) => (n ? descendants(n, "pt").map((p) => { const v = kid(p, "v"); return v ? xml.slice(v.openEnd, v.closeStart) : ""; }) : []);
  const cats = pts(sers[0] ? kid(sers[0], "cat") : undefined);
  const head = `${sers.length} series${cats.length ? ` x ${cats.length} categories` : ""}`;
  const cap = (a: string[]) => (a.length > 12 ? [...a.slice(0, 12), "..."] : a).join(", ");
  const lines = sers.slice(0, 6).map((s, i) => `${pts(kid(s, "tx"))[0] || `Series ${i + 1}`}: ${cap(pts(kid(s, "val") ?? kid(s, "yVal")))}`);
  return [head, ...(cats.length ? [`categories: ${cap(cats)}`] : []), ...lines].join("; ");
}

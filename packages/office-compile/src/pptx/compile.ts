import { type Bullet, type DeckChartSpec, type DeckSpec, formatMoney, hasPlaceholder, moneyColumns, type SlideSpec, type SpecIssue, totalsRow, totalWord, TYPE_SCALE } from "@vatsonai/office-spec";
import pptxgen from "pptxgenjs";
import { containBox, type ImageResolver, resolveImage } from "./image";
import {
  BOLD_WIDTH,
  chartPalette,
  contrastRatio,
  figureWidth,
  type FitParagraph,
  fitText,
  geometry,
  mix,
  type SlideGeometry,
  TYPE,
  textHeight,
  textOn,
  textWidth,
  wrappedLines,
} from "./layout";
import { cardsSlide, decisionSlide, marker } from "./cards";
import { ICON_PATHS } from "./icons";
import { finishMetadata, type Provenance } from "../metadata";
import { LEVEL_LABELS_DEG, postProcessDeck } from "./post-pass";

// DeckSpec -> .pptx with pptxgenjs. The model chose slide kinds and words; every
// position, size and colour is decided here from one grid (`geometry`), one size
// ladder (`TYPE`) and the spec theme. Text that would overflow steps down the
// ladder; if the smallest size still overflows, the slide gets a warning the
// tool feeds back to the model (split the slide or cut words).

export interface CompileDeckOptions {
  /** Resolves non-`data:` image sources (https, `asset:<id>`). Unresolved images become a labelled frame. */
  resolveImage?: ImageResolver;
  /** Opt-in machine-readable provenance (custom document properties). Default off. */
  provenance?: Provenance;
}

export interface CompiledDeck {
  bytes: Uint8Array;
  /** Layout findings: overflow after the fit guard, unresolved images, low contrast. */
  issues: SpecIssue[];
}

type Pptx = InstanceType<typeof pptxgen>;
export type Slide = ReturnType<Pptx["addSlide"]>;
type Colors = DeckSpec["theme"]["colors"];
type Border = { type: "solid"; pt: number; color: string } | { type: "none" };

const MASTER = { content: "OFFICE_CONTENT", cover: "OFFICE_COVER", section: "OFFICE_SECTION", plain: "OFFICE_PLAIN" } as const;

/** Name of the invisible base series of a waterfall; the post-pass gives it no fill and no legend entry. */
export const WATERFALL_BASE = "\u2063";
const BULLET_INDENT_PT = 18;
const LEVEL_INDENT_IN = 0.4;

const bulletOf = (b: Bullet) => (typeof b === "string" ? { text: b, level: 0 } : { text: b.text, level: b.level ?? 0 });

export async function compileDeck(spec: DeckSpec, opts: CompileDeckOptions = {}): Promise<CompiledDeck> {
  const g = geometry(spec.aspect);
  const c = spec.theme.colors;
  const { headFont, bodyFont } = spec.theme;
  const lang = spec.lang;
  const issues: SpecIssue[] = [];
  const warn = (path: string, message: string) => issues.push({ path, severity: "warning", message });

  if (contrastRatio(c.ink, c.paper) < 4.5) {
    warn("theme.colors", `ink ${c.ink} on paper ${c.paper} has contrast ${contrastRatio(c.ink, c.paper).toFixed(1)}:1; body text needs at least 4.5:1`);
  }

  const pptx = new pptxgen();
  if (spec.aspect === "4:3") {
    pptx.defineLayout({ name: "OFFICE_4x3", width: g.w, height: g.h });
    pptx.layout = "OFFICE_4x3";
  } else {
    pptx.layout = "LAYOUT_WIDE";
  }
  pptx.title = spec.title;
  // Without an author or subject pptxgenjs writes its own name there; the file belongs to the user, so leave them empty.
  pptx.author = spec.author ?? "";
  pptx.subject = "";
  if (spec.company) pptx.company = spec.company;
  pptx.theme = { headFontFace: headFont, bodyFontFace: bodyFont };
  const coverText = textOn(c.ink);

  const footerObjects = (color: string) =>
    spec.footer
      ? [
          {
            text: {
              text: spec.footer,
              options: { x: g.mx, y: g.footerY, w: g.cw - 1, h: 0.3, fontFace: bodyFont, fontSize: TYPE.footer, color, lang },
            },
          },
        ]
      : [];
  const slideNumber = (color: string) =>
    spec.slideNumbers
      ? { x: g.w - g.mx - 0.8, y: g.footerY, w: 0.8, h: 0.3, fontFace: bodyFont, fontSize: TYPE.footer, color, align: "right" as const }
      : undefined;

  pptx.defineSlideMaster({
    title: MASTER.content,
    background: { color: c.paper },
    objects: [
      { rect: { ...g.rule, fill: { color: c.accent }, line: { color: c.accent, width: 0 } } },
      ...footerObjects(c.muted),
      {
        placeholder: {
          options: {
            name: "title",
            type: "title",
            x: g.mx,
            y: g.titleY,
            w: g.cw,
            h: g.titleH,
            fontFace: headFont,
            fontSize: TYPE.slideTitle,
            bold: true,
            color: c.ink,
            align: "left",
            valign: "bottom",
            margin: 0,
          },
          text: "",
        },
      },
    ],
    slideNumber: slideNumber(c.muted),
  });
  // A real title placeholder on the cover, so the title and closing slides have a slide title
  // (accessibility checkers, the outline view and edits that anchor on the title find it).
  pptx.defineSlideMaster({
    title: MASTER.cover,
    background: { color: c.ink },
    objects: [
      {
        placeholder: {
          options: {
            name: "title",
            type: "title",
            ...coverTitleBox(g),
            fontFace: headFont,
            fontSize: TYPE.coverTitle,
            bold: true,
            color: coverText,
            align: "left",
            valign: "top",
            margin: 0,
          },
          text: "",
        },
      },
    ],
  });
  const sectionText = textOn(c.accent);
  pptx.defineSlideMaster({
    title: MASTER.section,
    background: { color: c.accent },
    objects: footerObjects(mix(c.accent, sectionText, 0.6)),
    slideNumber: slideNumber(mix(c.accent, sectionText, 0.6)),
  });

  pptx.defineSlideMaster({ title: MASTER.plain, background: { color: c.paper }, objects: footerObjects(c.muted), slideNumber: slideNumber(c.muted) });

  const ctx: Ctx = { pptx, g, c, headFont, bodyFont, lang, warn, coverText, sectionText, resolveImage: opts.resolveImage };
  for (const [i, slide] of spec.slides.entries()) {
    const s = await addSlide(ctx, slide, `slides[${i}]`);
    if (slide.notes) s.addNotes(slide.notes);
  }

  const raw = (await pptx.write({ outputType: "uint8array", compression: true })) as Uint8Array;
  const bytes = await finishMetadata(await postProcessDeck(raw, lang, bodyFont, { headFont, colors: c }), opts.provenance);
  return { bytes, issues };
}

export interface Ctx {
  pptx: Pptx;
  g: SlideGeometry;
  c: Colors;
  headFont: string;
  bodyFont: string;
  lang: string;
  warn: (path: string, message: string) => void;
  coverText: string;
  sectionText: string;
  resolveImage?: ImageResolver;
}

async function addSlide(ctx: Ctx, slide: SlideSpec, path: string): Promise<Slide> {
  switch (slide.kind) {
    case "title":
    case "closing":
      return coverSlide(ctx, slide, path);
    case "section":
      return sectionSlide(ctx, slide, path);
    case "bullets": {
      const s = contentSlide(ctx, slide.title, path);
      const { g } = ctx;
      if (asCards(slide.bullets)) {
        textCards(ctx, s, slide.bullets.map((b) => ({ text: bulletOf(b).text })), { x: g.mx, y: g.bodyY, w: g.cw, h: g.bodyBottom - g.bodyY }, `${path}.bullets`);
        return s;
      }
      const area = { x: g.mx, y: g.bodyY, w: g.cw, h: g.bodyBottom - g.bodyY };
      const [list] = balanceLists([slide.bullets], area, TYPE.body);
      const dy = centreOffset(area.h, list.fits ? list.heightIn : Number.POSITIVE_INFINITY);
      bulletBox(ctx, s, slide.bullets, { ...area, y: area.y + dy, h: area.h - dy }, TYPE.body, `${path}.bullets`, list);
      return s;
    }
    case "twoColumn":
      return twoColumnSlide(ctx, slide, path);
    case "table":
      return tableSlide(ctx, slide, path);
    case "chart":
      return chartSlide(ctx, slide, path);
    case "stat":
      return statSlide(ctx, slide, path);
    case "imageText":
      return imageTextSlide(ctx, slide, path);
    case "timeline":
      return timelineSlide(ctx, slide, path);
    case "cards":
      return cardsSlide(ctx, slide, path);
    case "decision":
      return decisionSlide(ctx, slide, path);
    case "quote":
      return quoteSlide(ctx, slide, path);
    case "agenda":
      return agendaSlide(ctx, slide, path);
    case "comparison":
      return comparisonSlide(ctx, slide, path);
    case "kpis":
      return kpiSlide(ctx, slide, path);
  }
}

/** Title sizes for content slides: the placeholder's `fit: "shrink"` is ignored by LibreOffice, so we pick the size. */
const SLIDE_TITLE_LADDER = [TYPE.slideTitle, 28, 24, 22] as const;

export function contentSlide(ctx: Ctx, title: string, path: string): Slide {
  const s = ctx.pptx.addSlide({ masterName: MASTER.content });
  // Two bold lines at 28 pt need ~0.93 in of a 0.9 in box, so LibreOffice set the second line
  // through the master's title rule. Measure the title and step down until it fits the box.
  const { g } = ctx;
  const fit = fitText([{ text: title, bold: true }], { w: g.cw, h: g.titleH }, SLIDE_TITLE_LADDER, 0);
  if (!fit.fits) ctx.warn(`${path}.title`, `Title needs more than two lines even at ${fit.fontPt} pt; shorten it`);
  // The size rides the run: pptxgenjs merges the placeholder's own options (28 pt) over the box options.
  s.addText([{ text: title, options: { fontSize: fit.fontPt } }], { placeholder: "title", align: "left", lang: ctx.lang, fit: "shrink" });
  return s;
}

/** A single-line or wrapped box at a fixed size; warns when the estimate overflows. */
function fixedText(
  ctx: Ctx,
  s: Slide,
  text: string,
  box: { x: number; y: number; w: number; h: number },
  style: Record<string, unknown> & { fontSize: number },
  path: string,
) {
  const fit = fitText([{ text, bold: style.bold === true }], box, [style.fontSize], 0);
  if (!fit.fits) ctx.warn(path, `Text does not fit its ${box.w.toFixed(1)}x${box.h.toFixed(1)} in box at ${style.fontSize} pt; shorten it`);
  s.addText(text, { ...box, fontFace: ctx.bodyFont, lang: ctx.lang, margin: 0, ...style });
}

function bulletParas(bullets: readonly Bullet[], fontPt: number, spacing: number = BULLET_SPACING[BULLET_SPACING.length - 1]): FitParagraph[] {
  return bullets.map((b) => {
    const { text, level } = bulletOf(b);
    return { text, indent: BULLET_INDENT_PT / 72 + level * LEVEL_INDENT_IN, spaceAfterPt: Math.round(fontPt * spacing) };
  });
}

/** Space after a bullet, in multiples of its font size: wider for a short list, 0.5 when the list is long. */
const BULLET_SPACING = [1, 0.75, 0.5] as const;
/** A short list spreads its bullets until it fills this share of its box. */
const SPREAD_FILL = 0.6;

export interface ListLayout {
  fontPt: number;
  /** Space after each bullet, in multiples of `fontPt`. */
  spacing: number;
  /** Estimated height of the list in inches. */
  heightIn: number;
  fits: boolean;
}

/**
 * Sizes bullet lists that share a slide (one list, or the two columns). Each
 * list takes the largest ladder size that fits its box, as before; then all
 * lists share the widest bullet spacing at which every one of them still fills
 * at most `SPREAD_FILL` of the box, so three short bullets do not huddle under
 * the title. A list that does not fit keeps the tight spacing.
 */
export function balanceLists(lists: readonly (readonly Bullet[])[], box: { w: number; h: number }, ladder: readonly number[]): ListLayout[] {
  const fits = lists.map((bullets) => fitText((pt) => bulletParas(bullets, pt), box, ladder));
  const tight = BULLET_SPACING[BULLET_SPACING.length - 1];
  const at = (spacing: number) => lists.map((bullets, i) => textHeight(bulletParas(bullets, fits[i].fontPt, spacing), box.w, fits[i].fontPt));
  const allFit = fits.every((f) => f.fits);
  const spacing = allFit ? (BULLET_SPACING.find((sp) => sp === tight || at(sp).every((h) => h <= SPREAD_FILL * box.h)) ?? tight) : tight;
  const heights = at(spacing);
  return fits.map((f, i) => ({ fontPt: f.fontPt, spacing, heightIn: f.fits ? heights[i] : f.heightIn, fits: f.fits }));
}

/**
 * How far to move a group of `groupH` inches down so it sits in the middle of
 * an area `areaH` high. A group that fills the area (or overflows it) stays at
 * the top. Measured on the estimate, which runs a little tall, so the group
 * lands at or slightly above the middle.
 */
export function centreOffset(areaH: number, groupH: number): number {
  return Number.isFinite(groupH) ? Math.max(0, (areaH - groupH) / 2) : 0;
}

function bulletBox(
  ctx: Ctx,
  s: Slide,
  bullets: readonly Bullet[],
  box: { x: number; y: number; w: number; h: number },
  ladder: readonly number[],
  path: string,
  layout?: ListLayout,
) {
  const fit = layout ?? { ...fitText((pt) => bulletParas(bullets, pt), box, ladder), spacing: BULLET_SPACING[BULLET_SPACING.length - 1] };
  if (!fit.fits) {
    ctx.warn(path, `Bullets overflow the slide even at ${fit.fontPt} pt (need ~${fit.heightIn.toFixed(1)} in, have ${box.h.toFixed(1)} in); cut words or split the slide`);
  }
  const runs = bullets.map((b) => {
    const { text, level } = bulletOf(b);
    return {
      text,
      options: {
        bullet: level === 0 ? { indent: BULLET_INDENT_PT } : { indent: BULLET_INDENT_PT, characterCode: "2013" },
        indentLevel: level,
        breakLine: true,
        paraSpaceAfter: Math.round(fit.fontPt * fit.spacing),
        fontSize: level === 0 ? fit.fontPt : Math.max(ladder[ladder.length - 1], fit.fontPt - 2),
        color: level === 0 ? ctx.c.ink : mix(ctx.c.ink, ctx.c.paper, 0.2),
      },
    };
  });
  s.addText(runs, { ...box, fontFace: ctx.bodyFont, color: ctx.c.ink, valign: "top", lang: ctx.lang, lineSpacingMultiple: 1.05 });
}

/** Where the cover's title sits: the same box for the placeholder and the fit check. */
function coverTitleBox(g: SlideGeometry) {
  return { x: g.mx + 0.2, y: 2.3, w: g.cw - 0.4, h: 1.6 };
}

function coverSlide(ctx: Ctx, slide: Extract<SlideSpec, { kind: "title" | "closing" }>, path: string): Slide {
  const { g, c } = ctx;
  const s = ctx.pptx.addSlide({ masterName: MASTER.cover });
  const titleBox = coverTitleBox(g);
  const fit = fitText([{ text: slide.title, bold: true }], titleBox, [TYPE.coverTitle, 36, 32], 0);
  if (!fit.fits) ctx.warn(`${path}.title`, "Title is too long for the cover; shorten it");
  s.addShape(ctx.pptx.ShapeType.rect, { x: titleBox.x, y: 2.05, w: 1.2, h: 0.08, fill: { color: c.accent2 }, line: { color: c.accent2, width: 0 } });
  s.addText([{ text: slide.title, options: { fontSize: fit.fontPt } }], { placeholder: "title", align: "left", valign: "top", lang: ctx.lang });
  const sub = mix(ctx.coverText, c.ink, 0.25);
  const subY = titleBox.y + Math.min(titleBox.h, fit.heightIn) + 0.3;
  if (slide.subtitle) {
    fixedText(ctx, s, slide.subtitle, { x: titleBox.x, y: subY, w: titleBox.w, h: 0.9 }, { fontSize: 20, color: sub, valign: "top" }, `${path}.subtitle`);
  }
  if (slide.kind === "closing" && slide.contact) {
    fixedText(ctx, s, slide.contact, { x: titleBox.x, y: 5.4, w: titleBox.w, h: 0.5 }, { fontSize: 16, color: sub }, `${path}.contact`);
  }
  return s;
}

function sectionSlide(ctx: Ctx, slide: Extract<SlideSpec, { kind: "section" }>, path: string): Slide {
  const { g } = ctx;
  const s = ctx.pptx.addSlide({ masterName: MASTER.section });
  const box = { x: g.mx + 0.2, y: 2.6, w: g.cw - 0.4, h: 1.3 };
  const fit = fitText([{ text: slide.title, bold: true }], box, [TYPE.sectionTitle, 32, 28], 0);
  if (!fit.fits) ctx.warn(`${path}.title`, "Section title is too long; shorten it");
  s.addText(slide.title, { ...box, fontFace: ctx.headFont, fontSize: fit.fontPt, bold: true, color: ctx.sectionText, valign: "bottom", margin: 0, lang: ctx.lang });
  if (slide.subtitle) {
    fixedText(
      ctx,
      s,
      slide.subtitle,
      { x: box.x, y: 4.05, w: box.w, h: 0.9 },
      { fontSize: 20, color: mix(ctx.sectionText, ctx.c.accent, 0.2), valign: "top" },
      `${path}.subtitle`,
    );
  }
  return s;
}

/** Most characters a card holds; a short list of 2-4 such points renders as numbered cards. */
const CARD_TEXT_CHARS = 110;

/** A short flat list (2-4 level-0 points, none long) that would float in an empty slide as bullets. */
export function asCards(bullets: readonly Bullet[]): boolean {
  return bullets.length >= 2 && bullets.length <= 4 && bullets.every((b) => bulletOf(b).level === 0 && bulletOf(b).text.length <= CARD_TEXT_CHARS);
}

const CARD_TEXT_LADDER = [22, 20, 18, 16] as const;

/**
 * Short points as numbered tinted cards in a row (a heading over the text when given),
 * centred in `box`. All cards share one text size, the largest at which every text fits.
 */
function textCards(ctx: Ctx, s: Slide, items: readonly { heading?: string; text: string }[], box: { x: number; y: number; w: number; h: number }, path: string) {
  const { c } = ctx;
  const n = items.length;
  const cardW = (box.w - CARD_GAP_IN * (n - 1)) / n;
  const inner = cardW - 2 * CARD_PAD_IN;
  const badge = 0.5;
  const headH = (t?: string) => (t ? textHeight([{ text: t, bold: true }], inner, 20, 0) + 0.1 : 0);
  const textPt = CARD_TEXT_LADDER.find((pt) => items.every((it) => badge + 0.2 + headH(it.heading) + textHeight([{ text: it.text }], inner, pt, 0) <= box.h * 0.8)) ?? CARD_TEXT_LADDER[CARD_TEXT_LADDER.length - 1];
  const contentH = Math.max(...items.map((it) => badge + 0.2 + headH(it.heading) + textHeight([{ text: it.text }], inner, textPt, 0)));
  const cardH = Math.min(box.h, Math.max(contentH + 2 * CARD_PAD_IN, box.h * 0.6));
  if (contentH + 2 * CARD_PAD_IN > box.h + 0.01) ctx.warn(path, "Points do not fit their cards; cut words or split the slide");
  const top = box.y + Math.max(0, (box.h - cardH) / 2);
  items.forEach((it, i) => {
    const x = box.x + i * (cardW + CARD_GAP_IN);
    s.addShape(ctx.pptx.ShapeType.rect, { x, y: top, w: cardW, h: cardH, fill: { color: mix(c.accent, c.paper, 0.9) }, line: { color: mix(c.accent, c.paper, 0.9), width: 0 } });
    s.addShape(ctx.pptx.ShapeType.ellipse, { x: x + CARD_PAD_IN, y: top + CARD_PAD_IN, w: badge, h: badge, fill: { color: c.accent }, line: { color: c.accent, width: 0 } });
    s.addText(String(i + 1), { x: x + CARD_PAD_IN, y: top + CARD_PAD_IN, w: badge, h: badge, fontFace: ctx.headFont, fontSize: 16, bold: true, color: c.paper, align: "center", valign: "middle", margin: 0, lang: ctx.lang });
    let y = top + CARD_PAD_IN + badge + 0.2;
    if (it.heading) {
      const h = headH(it.heading);
      s.addText(it.heading, { x: x + CARD_PAD_IN, y, w: inner, h, fontFace: ctx.headFont, fontSize: 20, bold: true, color: c.ink, valign: "top", margin: 0, lang: ctx.lang });
      y += h;
    }
    s.addText(it.text, { x: x + CARD_PAD_IN, y, w: inner, h: Math.max(0.4, top + cardH - CARD_PAD_IN - y), fontFace: ctx.bodyFont, fontSize: textPt, color: c.ink, valign: "top", margin: 0, lang: ctx.lang });
  });
}

function twoColumnSlide(ctx: Ctx, slide: Extract<SlideSpec, { kind: "twoColumn" }>, path: string): Slide {
  const { g, c } = ctx;
  const s = contentSlide(ctx, slide.title, path);
  // One short point per column: two cards (heading over text) instead of two lonely bullets.
  if (slide.left.bullets.length === 1 && slide.right.bullets.length === 1 && asCards([...slide.left.bullets, ...slide.right.bullets])) {
    const items = [slide.left, slide.right].map((col) => ({ heading: col.heading, text: bulletOf(col.bullets[0]!).text }));
    textCards(ctx, s, items, { x: g.mx, y: g.bodyY, w: g.cw, h: g.bodyBottom - g.bodyY }, `${path}.cards`);
    return s;
  }
  const gap = 0.5;
  const colW = (g.cw - gap) / 2;
  const hasHeading = Boolean(slide.left.heading || slide.right.heading);
  // Headings and both lists move as one group, centred in the body area by its measured height.
  const headH = hasHeading ? 0.75 : 0;
  const areaH = g.bodyBottom - g.bodyY;
  const lists = balanceLists([slide.left.bullets, slide.right.bullets], { w: colW, h: areaH - headH }, TYPE.column);
  const groupH = lists.every((l) => l.fits) ? headH + Math.max(...lists.map((l) => l.heightIn)) : Number.POSITIVE_INFINITY;
  const top = g.bodyY + centreOffset(areaH, groupH);
  [slide.left, slide.right].forEach((col, i) => {
    const x = g.mx + i * (colW + gap);
    const side = i === 0 ? "left" : "right";
    let y = top;
    if (hasHeading) {
      if (col.heading) {
        // A tone puts a + or - marker before the heading (what worked / what did not).
        const toned = col.tone && col.tone !== "neutral";
        const m = marker(col.tone, i, c.accent);
        if (toned) {
          s.addShape(ctx.pptx.ShapeType.ellipse, { x, y: y + 0.05, w: 0.4, h: 0.4, fill: { color: m.color }, line: { color: m.color, width: 0 } });
          s.addText(m.text, { x, y: y + 0.05, w: 0.4, h: 0.4, fontFace: ctx.headFont, fontSize: 18, bold: true, color: textOn(m.color), align: "center", valign: "middle", margin: 0, lang: ctx.lang });
        }
        const hx = toned ? x + 0.55 : x;
        fixedText(ctx, s, col.heading, { x: hx, y, w: colW - (hx - x), h: 0.5 }, { fontFace: ctx.headFont, fontSize: 20, bold: true, color: toned ? c.ink : i === 0 ? c.accent : c.accent2 }, `${path}.${side}.heading`);
      }
      s.addShape(ctx.pptx.ShapeType.line, { x, y: y + 0.58, w: colW, h: 0, line: { color: mix(c.ink, c.paper, 0.8), width: 0.75 } });
      y += 0.75;
    }
    bulletBox(ctx, s, col.bullets, { x, y, w: colW, h: g.bodyBottom - y }, TYPE.column, `${path}.${side}.bullets`, lists[i]);
  });
  return s;
}

/** Most decimals a table number shows. */
const MAX_TABLE_DECIMALS = 2;

/**
 * Decimals for each table column: the most any number in it has (up to two),
 * so a column reads "4.2" over "4.0" instead of "4.2" over "4". Text cells
 * ("34%", "+0.7") are written as given and do not count.
 */
export function columnDecimals(rows: readonly (readonly (string | number | null)[])[], columns: number): number[] {
  return Array.from({ length: columns }, (_, ci) =>
    Math.max(
      0,
      ...rows.map((r) => {
        const v = r[ci];
        if (typeof v !== "number" || !Number.isFinite(v)) return 0;
        const fixed = v.toFixed(MAX_TABLE_DECIMALS);
        // toFixed writes 1e21 and above in exponent form, with no decimals.
        return fixed.includes(".") ? fixed.replace(/0+$/, "").length - fixed.indexOf(".") - 1 : 0;
      }),
    ),
  );
}

function formatCell(v: string | number | null, lang: string, decimals: number): string {
  if (v === null) return "";
  if (typeof v === "number") return new Intl.NumberFormat(lang, { minimumFractionDigits: decimals, maximumFractionDigits: decimals }).format(v);
  return v;
}

function tableSlide(ctx: Ctx, given: Extract<SlideSpec, { kind: "table" }>, path: string): Slide {
  const { g, c } = ctx;
  const slide = withTotals(given, ctx.lang);
  const s = contentSlide(ctx, slide.title, path);
  const cols = slide.columns.length;
  const decimals = columnDecimals(slide.rows, cols);
  const money = moneyColumns(slide.columns, slide.rows, slide.currency);
  const text = slide.rows.map((r) => r.map((v, ci) => (typeof v === "number" && money[ci] ? formatMoney(v, money[ci]!, ctx.lang, decimals[ci]) : formatCell(v, ctx.lang, decimals[ci]))));
  const align = slide.columns.map(
    (_, ci) => slide.align?.[ci] ?? (slide.rows.every((r) => r[ci] === null || typeof r[ci] === "number" || (typeof r[ci] === "string" && hasPlaceholder(r[ci] as string) && slide.rows.some((x) => typeof x[ci] === "number"))) ? "right" : "left"),
  );

  const width = cols <= 2 ? Math.min(g.cw, Math.max(cols * 3, longestChars(slide.columns, text) * 0.22)) : g.cw;
  // A note line under the table takes its height from the body area.
  const noteH = slide.note ? textHeight([{ text: slide.note }], g.cw, TYPE.takeaway, 0) + 0.2 : 0;
  const areaH = g.bodyBottom - g.bodyY - noteH;
  let fontPt: number = TYPE.table[TYPE.table.length - 1];
  let colW: number[] = [];
  let rowH: number[] = [];
  let fits = false;
  for (const pt of TYPE.table) {
    fontPt = pt;
    const cw = tableColumns(slide.columns, text, width, pt);
    colW = cw.colW;
    // Each row is as tall as its tallest wrapped cell, so one long cell does not stretch every row.
    const lineH = (pt * 1.25) / 72;
    rowH = [slide.columns, ...text].map((r) => {
      const lines = Math.max(...r.map((cell, ci) => fitLines(cell, colW[ci], pt)));
      return Math.max(0.4, lines * lineH + 0.16);
    });
    if (cw.wordsFit && rowH.reduce((a, b) => a + b, 0) <= areaH) {
      fits = true;
      break;
    }
  }
  if (!fits) ctx.warn(`${path}.rows`, `Table does not fit the slide even at ${fontPt} pt; drop rows or columns, or split it`);
  let sumH = rowH.reduce((a, b) => a + b, 0);
  if (sumH > areaH) rowH = rowH.map((h) => (h * areaH) / sumH);
  // A short table leaves the lower half empty: give its rows more air (up to
  // TABLE_GROW, at most TABLE_FILL of the body), then centre it by its measured height.
  const grow = Math.min(TABLE_GROW, (areaH * TABLE_FILL) / sumH);
  if (grow > 1) rowH = rowH.map((h) => h * grow);
  sumH = rowH.reduce((a, b) => a + b, 0);

  const line: Border = { type: "solid", pt: 0.5, color: mix(c.ink, c.paper, 0.82) };
  const none: Border = { type: "none" };
  // Rules between rows only (top, right, bottom, left): no verticals, the columns read by their alignment.
  const border: [Border, Border, Border, Border] = [line, none, line, none];
  const stripe = mix(c.accent, c.paper, 0.93);
  const head = slide.columns.map((h, ci) => ({
    text: h,
    options: { bold: true, color: textOn(c.ink), fill: { color: c.ink }, align: align[ci], border },
  }));
  const last = text.length - 1;
  const body = text.map((r, ri) =>
    r.map((cell, ci) => {
      const total = slide.highlightLastRow && ri === last;
      return {
        text: cell,
        options: {
          align: align[ci],
          bold: total,
          fill: { color: total ? mix(c.accent, c.paper, 0.82) : ri % 2 ? stripe : c.paper },
          border: total ? ([{ type: "solid" as const, pt: 1.5, color: c.ink }, none, line, none] as [Border, Border, Border, Border]) : border,
        },
      };
    }),
  );
  const tableY = g.bodyY + centreOffset(areaH, sumH);
  if (slide.note) {
    fixedText(ctx, s, slide.note, { x: g.mx, y: tableY + sumH + 0.2, w: g.cw, h: noteH }, { fontSize: TYPE.takeaway, color: c.ink, valign: "top" }, `${path}.note`);
  }
  s.addTable([head, ...body], {
    x: g.mx,
    y: tableY,
    w: width,
    colW,
    rowH,
    fontFace: ctx.bodyFont,
    fontSize: fontPt,
    color: c.ink,
    border,
    valign: "middle",
    margin: [0.04, 0.1, 0.04, 0.1],
    lang: ctx.lang,
  });
  return s;
}

/** The table with its computed totals row appended (when `total` asks for one and a column can be totalled). */
export function withTotals<T extends { columns: string[]; rows: (string | number | null)[][]; total?: boolean | string }>(table: T, lang: string): T & { highlightLastRow?: boolean } {
  if (!table.total) return table;
  const row = totalsRow(table.columns, table.rows, typeof table.total === "string" ? table.total : totalWord(lang));
  return row ? { ...table, rows: [...table.rows, row], highlightLastRow: true } : table;
}

/** How much a short table's rows may grow, and the share of the body it then fills at most. */
export const TABLE_GROW = 1.7;
export const TABLE_FILL = 0.75;

function longestChars(columns: readonly string[], rows: readonly string[][]): number {
  return columns.map((h, ci) => Math.max(h.length, ...rows.map((r) => (r[ci] ?? "").length), 4)).reduce((a, b) => a + b, 0);
}

/** Cell padding left + right (the table margin) plus a little slack for bold headers. */
const CELL_PAD = 0.28;
/** Head room on the longest word of a column, so it never breaks inside the word. */
const WORD_SAFETY = 1.08;

/**
 * Column widths at `fontPt`: every column first gets room for its longest
 * word (header included), so dates, amounts and names never break mid-token.
 * Columns whose whole text fits a fair share of what is left get all of it
 * (smallest first), and the columns that must wrap anyway share the rest
 * above their longest word. `wordsFit` is false when even the longest words
 * do not fit side by side.
 */
export function tableColumns(
  columns: readonly string[],
  rows: readonly string[][],
  width: number,
  fontPt: number,
  cellPad = CELL_PAD,
): { colW: number[]; wordsFit: boolean } {
  const cells = (ci: number) => rows.map((r) => r[ci] ?? "");
  // The header row is bold, and the width estimate runs a little short for some fonts: a word that only
  // just fits on paper breaks inside the word ("Mediu-m") on screen, so the narrowest width keeps a margin.
  const minW = columns.map((h, ci) => Math.max(textWidth(h, fontPt, true) * BOLD_WIDTH, ...cells(ci).map((t) => textWidth(t, fontPt, true))) * WORD_SAFETY + cellPad);
  const wantW = columns.map((h, ci) => Math.max(0.6, textWidth(h, fontPt) * BOLD_WIDTH, ...cells(ci).map((t) => textWidth(t, fontPt))) + cellPad);
  const sum = (xs: number[]) => xs.reduce((a, b) => a + b, 0);
  if (sum(wantW) <= width) return { colW: wantW.map((w) => (w / sum(wantW)) * width), wordsFit: true };
  if (sum(minW) >= width) return { colW: minW.map((w) => (w / sum(minW)) * width), wordsFit: sum(minW) <= width };

  const colW = [...minW];
  let open = columns.map((_, i) => i);
  let left = width;
  // Water-fill: settle every column whose full text fits the fair share.
  for (;;) {
    const fair = left / open.length;
    const settled = open.filter((i) => wantW[i] <= fair);
    if (settled.length === 0 || settled.length === open.length) break;
    for (const i of settled) {
      colW[i] = wantW[i];
      left -= wantW[i];
    }
    open = open.filter((i) => !settled.includes(i));
  }
  const openMin = sum(open.map((i) => minW[i]));
  if (openMin > left) {
    // Settling starved the wrapping columns of their longest word: fall back to sharing everything.
    const extra = wantW.map((w, i) => w - minW[i]);
    return { colW: minW.map((w, i) => w + (extra[i] / sum(extra)) * (width - sum(minW))), wordsFit: true };
  }
  const extra = open.map((i) => wantW[i] - minW[i]);
  open.forEach((i, k) => {
    colW[i] = minW[i] + (extra[k] / sum(extra)) * (left - openMin);
  });
  return { colW, wordsFit: true };
}

function fitLines(text: string, widthIn: number, fontPt: number): number {
  const fit = fitText([{ text: text || " " }], { w: widthIn, h: Number.POSITIVE_INFINITY }, [fontPt]);
  return Math.max(1, Math.round(((fit.heightIn - 0.2) * 72) / (fontPt * 1.2)));
}

/** Below this share of a 0-based axis the line's slope is hard to read (office-render FLAT_LINE_FILL is 0.4). */
const LINE_FROM_ZERO_FILL = 0.5;

/**
 * Value-axis minimum for a line chart, or undefined to keep Office's own scale.
 *
 * A line is read by its slope, so an axis from 0 under 142..184 draws it flat in
 * the top quarter of the plot. When all values are positive and the data moves
 * through less than half of a 0-based axis, the axis starts one round step below
 * the data instead (142..184 -> 120). Bars and areas are read by their length
 * from the baseline and always keep 0.
 */
export function lineAxisMin(values: readonly (number | null)[]): number | undefined {
  const nums = values.filter((v): v is number => v !== null && Number.isFinite(v));
  if (nums.length < 2) return undefined;
  const lo = Math.min(...nums);
  const hi = Math.max(...nums);
  const span = hi - lo;
  if (lo <= 0 || span === 0 || span / hi >= LINE_FROM_ZERO_FILL) return undefined;
  const raw = span / 4;
  const mag = 10 ** Math.floor(Math.log10(raw));
  const step = ([1, 2, 2.5, 5, 10].find((m) => m * mag >= raw) ?? 10) * mag;
  // toPrecision: 23 x 0.05 is 1.1500000000000001, which would land in the chart XML as written.
  return Math.max(0, Number((Math.floor((lo - span / 4) / step) * step).toPrecision(12)));
}

/**
 * Value-axis minimum for bars, columns and areas: 0, unless a value is negative.
 *
 * These are read by their length from the baseline, so the axis must start at 0.
 * Without `<c:min>` Office and LibreOffice pick their own minimum and start the
 * axis near the data when the values are close (375k and 420k drew from 350k,
 * so one bar looked several times the other). Negative data keeps the auto
 * scale, which puts the 0 line inside the plot.
 */
export function barAxisMin(values: readonly (number | null)[]): 0 | undefined {
  return values.some((v) => v !== null && Number.isFinite(v) && v < 0) ? undefined : 0;
}

/** Widest column and thickest horizontal bar, in inches. */
const MAX_COLUMN_IN = 1.6;
const MAX_BAR_IN = 0.8;
/** The widest gap the chart format allows, in percent of a bar. */
const MAX_GAP_PCT = 500;

/**
 * Gap between the bars of one category and the next, in percent of a bar:
 * `base`, or more when few categories would turn the bars into slabs.
 * `lengthIn` is the length of the category axis, `sideBySide` the number of
 * bars in one category (1 for a stack).
 */
function barGapPct(base: number, lengthIn: number, categories: number, sideBySide: number, maxIn: number): number {
  return Math.min(MAX_GAP_PCT, Math.max(base, Math.ceil((lengthIn / categories / maxIn - sideBySide) * 100)));
}

const CATEGORY_LABEL_PT = 13;
const CATEGORY_LABEL_LADDER = [CATEGORY_LABEL_PT, 12, 11] as const;
const CATEGORY_LABEL_MAX_LINES = 4;
/** Width a value axis with its labels and title takes from the plot, in inches. */
const VALUE_AXIS_IN = 0.75;

/**
 * Category labels under a chart. A name too long for one line makes PowerPoint
 * and LibreOffice tilt every label, which can take half of the plot. Names that
 * fit in a few level lines are kept level; others are left to the program.
 */
function categoryLabels(categories: readonly string[], plotWidthIn: number): { catAxisLabelFontSize: number; catAxisLabelRotate?: number } {
  const slot = (plotWidthIn / categories.length) * 0.92;
  const lines = (pt: number) => Math.max(...categories.map((name) => wrappedLines(name, slot, pt)));
  if (lines(CATEGORY_LABEL_PT) <= 1) return { catAxisLabelFontSize: CATEGORY_LABEL_PT };
  const words = categories.flatMap((name) => name.split(/\s+/));
  const pt = CATEGORY_LABEL_LADDER.find((size) => lines(size) <= CATEGORY_LABEL_MAX_LINES && words.every((word) => textWidth(word, size) <= slot));
  return pt ? { catAxisLabelFontSize: pt, catAxisLabelRotate: LEVEL_LABELS_DEG } : { catAxisLabelFontSize: CATEGORY_LABEL_PT };
}

const CHART_TYPE = { column: "bar", bar: "bar", line: "line", area: "area", pie: "pie", doughnut: "doughnut" } as const;

/** Legend text size on deck charts, in points. */
const LEGEND_PT = 14;
/** Legend swatch, its spacing and padding beside the longest label. */
const LEGEND_KEY_IN = 0.45;
/** Space kept between the pie and its legend, and round the pair. */
const PIE_LEGEND_GAP_IN = 0.3;

/**
 * Frame for a pie or doughnut with its legend on the right. A round plot keeps
 * its aspect, and Office and LibreOffice centre it in what the legend leaves
 * while pinning the legend to the frame's right edge, so a full-width frame
 * drew the legend about 3 in from the pie (office-render `detachedPieLegends`).
 * The frame is cut to the pie (its height) plus the legend's measured width and
 * centred in the body, so pie and key read as one figure.
 */
export function roundChartBox(box: { x: number; y: number; w: number; h: number }, categories: readonly string[]) {
  const legendW = Math.max(0, ...categories.map((cat) => textWidth(cat, LEGEND_PT))) + LEGEND_KEY_IN;
  const w = Math.min(box.w, box.h + PIE_LEGEND_GAP_IN * 3 + legendW);
  return { ...box, x: box.x + (box.w - w) / 2, w };
}

function chartSlide(ctx: Ctx, slide: Extract<SlideSpec, { kind: "chart" }>, path: string): Slide {
  const { g, c } = ctx;
  const s = contentSlide(ctx, slide.title, path);
  let y = g.bodyY;
  if (slide.takeaway) {
    fixedText(ctx, s, slide.takeaway, { x: g.mx, y, w: g.cw, h: 0.55 }, { fontSize: TYPE.takeaway, color: c.ink, valign: "top" }, `${path}.takeaway`);
    y += 0.7;
  }
  if (!slide.stats?.length) {
    addChart(ctx, s, slide.chart, { x: g.mx, y, w: g.cw, h: g.bodyBottom - y });
    return s;
  }
  // Chart left, key figures right as tinted cards: one slide carries the series and its headline numbers.
  const gap = 0.4;
  const chartW = g.cw * CHART_WITH_STATS_SHARE;
  addChart(ctx, s, slide.chart, { x: g.mx, y, w: chartW, h: g.bodyBottom - y });
  statCards(ctx, s, slide.stats, { x: g.mx + chartW + gap, y, w: g.cw - chartW - gap, h: g.bodyBottom - y }, "column", `${path}.stats`);
  return s;
}

/**
 * Height of a one-line figure's frame in em. Calibri's glyph box (ascent plus
 * descent) is 1.22 em, Arial's 1.12: a 1.2 em frame was too short for it.
 */
const FIGURE_LINE_EM = 1.3;

/** Share of the content width the chart keeps when key figures sit beside it. */
const CHART_WITH_STATS_SHARE = 0.64;
const CARD_PAD_IN = 0.25;
const CARD_GAP_IN = 0.25;
const CARD_VALUE_LADDER = [54, 44, 40, 36, 32, 28, 24] as const;
const CARD_CAPTION_PT = 16;
const CARD_ICON_IN = 0.45;

/**
 * Key figures as tinted cards (value in the accent, caption under it) in `box`:
 * side by side (`row`) or stacked (`column`). Cards share one value size, the
 * largest at which every value fits its card on one line.
 */
function statCards(
  ctx: Ctx,
  s: Slide,
  stats: readonly { value: string; caption: string; icon?: string }[],
  box: { x: number; y: number; w: number; h: number },
  dir: "row" | "column",
  path: string,
  ladder: readonly number[] = CARD_VALUE_LADDER,
) {
  const { c } = ctx;
  const n = stats.length;
  const cardW = dir === "row" ? (box.w - CARD_GAP_IN * (n - 1)) / n : box.w;
  const inner = cardW - 2 * CARD_PAD_IN;
  const widest = (pt: number) => Math.max(...stats.map((st) => figureWidth(st.value, pt) * BOLD_WIDTH));
  // Keep 10% slack: the glyph estimate runs narrow for bold words ("18 months" wrapped at 80 pt).
  const valuePt = ladder.find((pt) => widest(pt) <= inner * 0.9) ?? ladder[ladder.length - 1];
  if (widest(valuePt) > inner + CARD_PAD_IN) ctx.warn(path, `A figure does not fit its card on one line even at ${valuePt} pt; shorten it or use fewer figures`);
  const valueH = (valuePt * FIGURE_LINE_EM) / 72 + 0.05;
  const captionH = Math.max(...stats.map((st) => textHeight([{ text: st.caption }], inner, CARD_CAPTION_PT, 0)));
  // An icon row above the values when any figure carries one, so values stay on one baseline.
  const iconH = stats.some((st) => st.icon) ? CARD_ICON_IN + 0.15 : 0;
  const contentH = iconH + valueH + 0.1 + captionH;
  const cardH = dir === "row" ? Math.min(box.h, Math.max(contentH + 2 * CARD_PAD_IN, box.h * 0.55)) : Math.min((box.h - CARD_GAP_IN * (n - 1)) / n, Math.max(contentH + 2 * CARD_PAD_IN, 1.6));
  const groupH = dir === "row" ? cardH : n * cardH + (n - 1) * CARD_GAP_IN;
  const top = box.y + Math.max(0, (box.h - groupH) / 2);
  if (contentH + 2 * CARD_PAD_IN > cardH + 0.01) ctx.warn(path, "Figures and captions do not fit their cards; shorten the captions or use fewer figures");
  stats.forEach((st, i) => {
    const x = dir === "row" ? box.x + i * (cardW + CARD_GAP_IN) : box.x;
    const y = dir === "row" ? top : top + i * (cardH + CARD_GAP_IN);
    s.addShape(ctx.pptx.ShapeType.rect, { x, y, w: cardW, h: cardH, fill: { color: mix(c.accent, c.paper, 0.9) }, line: { color: mix(c.accent, c.paper, 0.9), width: 0 } });
    const iy = y + Math.max(CARD_PAD_IN, (cardH - contentH) / 2);
    if (st.icon) addIcon(ctx, s, st.icon, { x: x + CARD_PAD_IN, y: iy, w: CARD_ICON_IN, h: CARD_ICON_IN }, c.accent, `${path}[${i}].icon`);
    const vy = iy + iconH;
    // Centred in a frame a little taller than the glyph box: a bottom-anchored Calibri figure ran 4 pt below its frame in LibreOffice.
    s.addText(st.value, { x: x + CARD_PAD_IN, y: vy, w: inner, h: valueH, fontFace: ctx.headFont, fontSize: valuePt, bold: true, color: c.accent, margin: 0, valign: "middle", lang: ctx.lang });
    fixedText(ctx, s, st.caption, { x: x + CARD_PAD_IN, y: vy + valueH + 0.1, w: inner, h: Math.max(captionH, y + cardH - CARD_PAD_IN - (vy + valueH + 0.1)) }, { fontSize: CARD_CAPTION_PT, color: c.ink, valign: "top" }, `${path}[${i}].caption`);
  });
}

/**
 * A waterfall as stacked columns: an invisible base, the start and total
 * bars, the rises and the falls (the post-pass hides the base). The running
 * total is assumed to stay at or above zero.
 */
export function waterfallSeries(values: readonly (number | null)[], totalLast: boolean): { base: number[]; total: number[]; up: number[]; down: number[] } {
  const out = { base: [] as number[], total: [] as number[], up: [] as number[], down: [] as number[] };
  let run = 0;
  values.forEach((raw, i) => {
    const v = raw ?? 0;
    const total = i === 0 || (totalLast && i === values.length - 1);
    if (total) {
      out.base.push(0), out.total.push(v), out.up.push(0), out.down.push(0);
      run = v;
      return;
    }
    const next = run + v;
    out.base.push(Math.min(run, next)), out.total.push(0), out.up.push(Math.max(v, 0)), out.down.push(Math.max(-v, 0));
    run = next;
  });
  return out;
}

const WATERFALL_LABELS: Record<string, [string, string, string]> = {
  hu: ["Összesen", "Növekedés", "Csökkenés"],
  de: ["Summe", "Anstieg", "Rückgang"],
  cs: ["Celkem", "Nárůst", "Pokles"],
  pl: ["Suma", "Wzrost", "Spadek"],
};

function addChart(ctx: Ctx, s: Slide, chart: DeckChartSpec, box: { x: number; y: number; w: number; h: number }) {
  if (chart.type === "waterfall") {
    const w = waterfallSeries(chart.series[0]!.values, chart.totalLast === true);
    const [totalName, upName, downName] = WATERFALL_LABELS[ctx.lang.slice(0, 2).toLowerCase()] ?? ["Total", "Increase", "Decrease"];
    const labels = chart.categories;
    const data = [
      { name: WATERFALL_BASE, labels, values: w.base },
      { name: totalName, labels, values: w.total },
      { name: upName, labels, values: w.up },
      { name: downName, labels, values: w.down },
    ];
    const axisColor = ctx.c.muted;
    const fmt = chart.numFmt ?? "#,##0";
    // Zero cells (a bar that is not a total, not a rise or not a fall) get no label.
    const showValues = chart.showValues === true;
    s.addChart(ctx.pptx.ChartType.bar, data, {
      ...box,
      ...(showValues
        ? { showValue: true, dataLabelFormatCode: `${fmt};${fmt};;`, dataLabelFontFace: ctx.bodyFont, dataLabelFontSize: 13, dataLabelColor: ctx.c.ink, dataLabelPosition: "inEnd" as const }
        : {}),
      barDir: "col",
      barGrouping: "stacked",
      barGapWidthPct: barGapPct(50, box.w - VALUE_AXIS_IN, labels.length, 1, MAX_COLUMN_IN),
      chartColors: [ctx.c.paper, mix(ctx.c.ink, ctx.c.paper, 0.35), "2E7D32", "C62828"],
      showLegend: true,
      legendPos: "b",
      legendFontFace: ctx.bodyFont,
      legendFontSize: LEGEND_PT,
      legendColor: ctx.c.ink,
      catAxisLabelFontFace: ctx.bodyFont,
    catAxisMajorTickMark: "none" as const,
    valAxisMajorTickMark: "none" as const,
      ...categoryLabels(labels, box.w - VALUE_AXIS_IN),
      catAxisLabelColor: axisColor,
      valAxisLabelFontFace: ctx.bodyFont,
      valAxisLabelFontSize: 12,
      valAxisLabelColor: axisColor,
      valAxisLabelFormatCode: fmt,
      valAxisLineShow: false,
      valGridLine: { color: mix(ctx.c.ink, ctx.c.paper, 0.88), size: 0.75 },
      catGridLine: { style: "none" },
      showValAxisTitle: Boolean(chart.unit),
      valAxisTitle: chart.unit,
      valAxisTitleFontFace: ctx.bodyFont,
      valAxisTitleFontSize: 12,
      valAxisTitleColor: axisColor,
      valAxisMinVal: 0,
      lang: ctx.lang,
    });
    return;
  }
  const combo = (chart.type === "column" || chart.type === "line") && chart.series.some((se) => (se.type && se.type !== chart.type) || se.secondaryAxis);
  if (!combo) {
    addPlainChart(ctx, s, chart, box);
    return;
  }
  // Combo: columns and lines, the series marked secondaryAxis on a value axis on the right.
  const { pptx, c } = ctx;
  const { primary: numFmt, secondary: secondaryFmt } = axisFormats(chart);
  const palette = chart.series.map((se, i) => se.color ?? chartPalette(c, chart.series.length)[i]!);
  const typeOf = (se: DeckChartSpec["series"][number]) => se.type ?? (chart.type === "line" ? "line" : "column");
  const anySecondary = chart.series.some((se) => se.secondaryAxis);
  const groups = (["column", "line"] as const).flatMap((type) =>
    [false, true].map((secondary) => ({ type, secondary, series: chart.series.map((se, i) => ({ se, i })).filter(({ se }) => typeOf(se) === type && Boolean(se.secondaryAxis) === secondary) })),
  ).filter((g) => g.series.length);
  const plotW = box.w - VALUE_AXIS_IN * (anySecondary ? 2 : 1);
  const types = groups.map((grp) => ({
    type: grp.type === "line" ? pptx.ChartType.line : pptx.ChartType.bar,
    data: grp.series.map(({ se }) => ({ name: se.name, labels: chart.categories, values: se.values })),
    options: {
      chartColors: grp.series.map(({ i }) => palette[i]!),
      ...(grp.type === "column" ? { barDir: "col", barGrouping: chart.stacked ? "stacked" : "clustered", barGapWidthPct: barGapPct(60, plotW, chart.categories.length, chart.stacked ? 1 : grp.series.length, MAX_COLUMN_IN) } : { lineSize: 2.5, lineDataSymbol: "circle", lineDataSymbolSize: 7 }),
      ...(grp.secondary ? { secondaryValAxis: true, secondaryCatAxis: true } : {}),
    },
  }));
  const axisColor = c.muted;
  const valAxis = (title?: string, fmt: string = numFmt) => ({
    showValAxisTitle: Boolean(title),
    valAxisTitle: title,
    valAxisTitleFontFace: ctx.bodyFont,
    valAxisTitleFontSize: 12,
    valAxisTitleColor: axisColor,
    valAxisLabelFontFace: ctx.bodyFont,
    valAxisLabelFontSize: 12,
    valAxisLabelColor: axisColor,
    valAxisLabelFormatCode: fmt,
    valAxisLineShow: false,
    valGridLine: title === undefined && anySecondary ? { style: "none" as const } : { color: mix(c.ink, c.paper, 0.88), size: 0.75 },
  });
  const secondaryName = chart.series.filter((se) => se.secondaryAxis).map((se) => se.name).join(", ");
  s.addChart(types as never, {
    ...box,
    showLegend: true,
    legendPos: "b",
    legendFontFace: ctx.bodyFont,
    legendFontSize: LEGEND_PT,
    legendColor: c.ink,
    catAxisLabelFontFace: ctx.bodyFont,
    catAxisMajorTickMark: "none" as const,
    valAxisMajorTickMark: "none" as const,
    ...categoryLabels(chart.categories, plotW),
    catAxisLabelColor: axisColor,
    catGridLine: { style: "none" },
    valAxes: anySecondary ? [{ ...valAxis(chart.unit ?? "") }, { ...valAxis(secondaryName, secondaryFmt), valGridLine: { style: "none" } }] : [valAxis(chart.unit ?? "")],
    catAxes: anySecondary ? [{ catAxisTitle: "" }, { catAxisHidden: true }] : [{ catAxisTitle: "" }],
    lang: ctx.lang,
  } as never);
}

const isPercentFmt = (fmt: string) => /%/.test(fmt.replace(/"[^"]*"/g, ""));

/** Values that read as shares (0.042 for 4.2%): every one between -1.5 and 1.5, and not all whole numbers. */
export function looksLikeShares(values: readonly (number | null)[]): boolean {
  const v = values.filter((x): x is number => typeof x === "number");
  return v.length > 0 && v.every((x) => Math.abs(x) <= 1.5) && v.some((x) => !Number.isInteger(x));
}

/**
 * Number formats of the two value axes of a combo chart. The second axis takes
 * `secondaryNumFmt`; without one, a rate beside amounts (values that read as
 * shares while `numFmt` is not a percent) gets 0%, and anything else `numFmt`.
 */
export function axisFormats(chart: DeckChartSpec): { primary: string; secondary: string } {
  const primary = chart.numFmt ?? "#,##0";
  if (chart.secondaryNumFmt) return { primary, secondary: chart.secondaryNumFmt };
  const secondaryValues = chart.series.filter((se) => se.secondaryAxis).flatMap((se) => se.values);
  return { primary, secondary: !isPercentFmt(primary) && looksLikeShares(secondaryValues) ? "0%" : primary };
}

/** Height of the unit caption over a chart whose value axis is dropped, in inches. */
const UNIT_CAPTION_IN = 0.4;
/** A chart with at most this many points shows a value on each by default. */
const LABEL_MAX_POINTS = 12;

/**
 * Value labels by default: on for columns and bars with up to three series and
 * `LABEL_MAX_POINTS` points, and for a single line with up to 8 points. Two
 * labelled lines collide where they cross; areas are read by their shape.
 */
export function defaultShowValues(type: DeckChartSpec["type"], seriesCount: number, categoryCount: number): boolean {
  if (type === "line") return seriesCount === 1 && categoryCount <= 8;
  if (type !== "column" && type !== "bar") return false;
  return seriesCount <= 3 && seriesCount * categoryCount <= LABEL_MAX_POINTS;
}

function addPlainChart(ctx: Ctx, s: Slide, chart: DeckChartSpec, box: { x: number; y: number; w: number; h: number }) {
  const { pptx, c } = ctx;
  const round = chart.type === "pie" || chart.type === "doughnut";
  const series = round ? chart.series.slice(0, 1) : chart.series;
  // The chart writer leaves an empty label out of the embedded workbook's shared strings but still points
  // its cell there, which shifts every later index; a space keeps the table whole and still reads as blank.
  const labels = chart.categories.map((l) => (l === "" ? " " : l));
  const data = series.map((se) => ({ name: se.name, labels, values: se.values }));
  const axisColor = c.muted;
  const grid = mix(c.ink, c.paper, 0.88);
  const numFmt = chart.numFmt ?? "#,##0";
  const showValues = chart.showValues ?? defaultShowValues(chart.type, series.length, chart.categories.length);
  // With a value on every point the value axis goes; its unit moves to a caption over the plot's top-left corner.
  const unitCaption = !round && showValues && chart.unit ? chart.unit : undefined;
  if (unitCaption) {
    s.addText(unitCaption, { x: box.x, y: box.y, w: box.w, h: UNIT_CAPTION_IN, fontFace: ctx.bodyFont, fontSize: TYPE_SCALE.deck.caption, color: c.muted, margin: 0, valign: "top", lang: ctx.lang });
    box = { ...box, y: box.y + UNIT_CAPTION_IN, h: box.h - UNIT_CAPTION_IN };
  }

  const common = {
    ...(round ? roundChartBox(box, chart.categories) : box),
    chartColors: round ? chartPalette(c, chart.categories.length) : series.map((se, i) => se.color ?? chartPalette(c, series.length)[i]!),
    showLegend: round || series.length > 1,
    legendPos: round ? ("r" as const) : ("b" as const),
    legendFontFace: ctx.bodyFont,
    legendFontSize: LEGEND_PT,
    legendColor: c.ink,
    dataLabelFontFace: ctx.bodyFont,
    dataLabelFontSize: 14,
    dataLabelColor: round ? textOn(c.accent) : c.ink,
    dataLabelFormatCode: numFmt,
    lang: ctx.lang,
  };

  if (round) {
    s.addChart(chart.type === "pie" ? pptx.ChartType.pie : pptx.ChartType.doughnut, data, {
      ...common,
      // Slices show their share. The label format applies to that fraction, so the
      // value format (#,##0) would print 0 or 1: the labels take a percent format.
      dataLabelFormatCode: "0%",
      showPercent: true,
      showValue: false,
      dataLabelPosition: chart.type === "pie" ? "bestFit" : undefined,
      holeSize: chart.type === "doughnut" ? 55 : undefined,
      dataBorder: { pt: 1, color: c.paper },
    });
    return;
  }

  const horizontal = chart.type === "bar";
  const plotW = box.w - (showValues ? 0 : VALUE_AXIS_IN);
  const axes = {
    catAxisLabelFontFace: ctx.bodyFont,
    catAxisMajorTickMark: "none" as const,
    valAxisMajorTickMark: "none" as const,
    ...(horizontal ? { catAxisLabelFontSize: CATEGORY_LABEL_PT } : categoryLabels(chart.categories, plotW)),
    catAxisLabelColor: axisColor,
    catAxisLineShow: true,
    catAxisLineColor: mix(c.ink, c.paper, 0.7),
    valAxisLabelFontFace: ctx.bodyFont,
    valAxisLabelFontSize: 12,
    valAxisLabelColor: axisColor,
    valAxisLabelFormatCode: numFmt,
    valAxisLineShow: false,
    // With a label on every bar the value axis and its grid only repeat the figures: drop them.
    valAxisHidden: showValues,
    valGridLine: showValues ? { style: "none" as const } : { color: grid, size: 0.75 },
    catGridLine: { style: "none" as const },
    showValAxisTitle: Boolean(chart.unit) && !showValues,
    valAxisTitle: chart.unit,
    valAxisTitleFontFace: ctx.bodyFont,
    valAxisTitleFontSize: 12,
    valAxisTitleColor: axisColor,
    showValue: showValues,
  };

  if (chart.type === "line") {
    const valAxisMinVal = lineAxisMin(series.flatMap((se) => se.values));
    s.addChart(pptx.ChartType.line, data, { ...common, ...axes, valAxisMinVal, lineSize: 2.5, lineDataSymbol: "circle", lineDataSymbolSize: 7, dataLabelPosition: "t" });
    return;
  }
  if (chart.type === "area") {
    const valAxisMinVal = barAxisMin(series.flatMap((se) => se.values));
    s.addChart(pptx.ChartType.area, data, { ...common, ...axes, valAxisMinVal, barGrouping: chart.stacked === "percent" ? "percentStacked" : chart.stacked ? "stacked" : "standard", chartColorsOpacity: 85 });
    return;
  }
  s.addChart(pptx.ChartType[CHART_TYPE[chart.type as keyof typeof CHART_TYPE]], data, {
    ...common,
    ...axes,
    valAxisMinVal: barAxisMin(series.flatMap((se) => se.values)),
    barDir: horizontal ? "bar" : "col",
    barGrouping: chart.stacked === "percent" ? "percentStacked" : chart.stacked ? "stacked" : "clustered",
    barGapWidthPct: barGapPct(series.length > 1 ? 60 : 80, horizontal ? box.h : plotW, chart.categories.length, chart.stacked ? 1 : series.length, horizontal ? MAX_BAR_IN : MAX_COLUMN_IN),
    dataLabelPosition: chart.stacked ? "ctr" : "outEnd",
    ...(chart.stacked === "percent" ? { valAxisLabelFormatCode: "0%", valAxisMaxVal: 1 } : {}),
  });
}

const STAT_LADDER = [96, 80, 66, 54, 44, 36] as const;

function statSlide(ctx: Ctx, slide: Extract<SlideSpec, { kind: "stat" }>, path: string): Slide {
  const { g } = ctx;
  const s = contentSlide(ctx, slide.title, path);
  // Tinted cards side by side, centred in the body: the figures own the slide instead of
  // floating in white space (one or two bare numbers read as an empty slide).
  statCards(ctx, s, slide.stats, { x: g.mx, y: g.bodyY, w: g.cw, h: g.bodyBottom - g.bodyY }, "row", `${path}.stats`, STAT_LADDER);
  return s;
}

async function imageTextSlide(ctx: Ctx, slide: Extract<SlideSpec, { kind: "imageText" }>, path: string): Promise<Slide> {
  const { g, c } = ctx;
  const s = contentSlide(ctx, slide.title, path);
  const gap = 0.5;
  const imgW = (g.cw - gap) * 0.5;
  const textW = g.cw - gap - imgW;
  const imgLeft = slide.imageSide === "left";
  const imgBox = { x: imgLeft ? g.mx : g.mx + textW + gap, y: g.bodyY, w: imgW, h: g.bodyBottom - g.bodyY };
  const textX = imgLeft ? g.mx + imgW + gap : g.mx;

  const image = await resolveImage(slide.image.src, ctx.resolveImage);
  if (image && slide.image.fit === "cover" && image.width && image.height) {
    // The frame is filled and the image's overflow cropped evenly on both sides.
    s.addImage({ data: image.dataUri, x: imgBox.x, y: imgBox.y, w: imgBox.w, h: (imgBox.w * image.height) / image.width, sizing: { type: "cover", w: imgBox.w, h: imgBox.h }, altText: slide.image.alt });
  } else if (image) {
    const placed = containBox(image.width && image.height ? { width: image.width, height: image.height } : null, imgBox);
    s.addImage({ data: image.dataUri, ...placed, altText: slide.image.alt });
  } else {
    ctx.warn(`${path}.image.src`, `Image "${slide.image.src}" could not be loaded; the slide shows a labelled frame instead`);
    s.addShape(ctx.pptx.ShapeType.rect, { ...imgBox, fill: { color: mix(c.ink, c.paper, 0.94) }, line: { color: mix(c.ink, c.paper, 0.8), width: 0.75 } });
    fixedText(ctx, s, slide.image.alt, { x: imgBox.x + 0.3, y: imgBox.y + imgBox.h / 2 - 0.4, w: imgBox.w - 0.6, h: 0.8 }, { fontSize: 14, color: c.muted, align: "center", valign: "middle" }, `${path}.image.alt`);
  }

  let y = g.bodyY;
  if (slide.body) {
    const box = { x: textX, y, w: textW, h: slide.bullets?.length ? 1.8 : g.bodyBottom - y };
    const fit = fitText([{ text: slide.body }], box, TYPE.column);
    if (!fit.fits) ctx.warn(`${path}.body`, `Text overflows next to the image even at ${fit.fontPt} pt; shorten it`);
    s.addText(slide.body, { ...box, fontFace: ctx.bodyFont, fontSize: fit.fontPt, color: c.ink, valign: "top", lang: ctx.lang });
    y += Math.min(box.h, fit.heightIn) + 0.2;
  }
  if (slide.bullets?.length) {
    bulletBox(ctx, s, slide.bullets, { x: textX, y, w: textW, h: g.bodyBottom - y }, TYPE.column, `${path}.bullets`);
  }
  return s;
}

/** Two 14 pt lines at 1.2 leading, plus a hair. */
const TIMELINE_LABEL_H = 0.5;
const TIMELINE_TITLE_LADDER = [18, 16, 14] as const;

/**
 * Where the timeline's line sits: the group (labels above the line, titles and bodies
 * below it) is centred in the body area by its measured height, so a short timeline no
 * longer hangs under the title with half the slide empty below it. The label boxes always
 * stay inside the body area.
 */
export function timelineLineY(bodyY: number, bodyBottom: number, group: { labelH: number; titleH: number; bodyH: number }): number {
  const above = 0.3 + group.labelH;
  const below = 0.45 + group.titleH + group.bodyH;
  const centred = (bodyY + bodyBottom + above - below) / 2;
  return Math.max(bodyY + 0.3 + TIMELINE_LABEL_H, centred);
}

/** Largest step-title size at which every title's longest bold word fits `widthIn`; undefined if none does. */
export function timelineTitlePt(titles: readonly string[], widthIn: number): number | undefined {
  return TIMELINE_TITLE_LADDER.find((pt) => titles.every((t) => textWidth(t, pt, true) * BOLD_WIDTH <= widthIn));
}

function timelineSlide(ctx: Ctx, slide: Extract<SlideSpec, { kind: "timeline" }>, path: string): Slide {
  const { g, c } = ctx;
  const s = contentSlide(ctx, slide.title, path);
  const n = slide.steps.length;
  const step = g.cw / n;
  const w = step - 0.25;
  // One size for every step title: the largest at which each title's longest
  // word fits the column, so LibreOffice never breaks a word ('Előlegrendsze|r').
  const titlePt = timelineTitlePt(slide.steps.map((st) => st.title), w);
  if (titlePt === undefined) ctx.warn(`${path}.steps`, `A step title word is too long for its ${w.toFixed(1)} in column even at 14 pt; shorten it or use fewer steps`);
  const stepTitlePt = titlePt ?? 14;
  const titleH = Math.max(...slide.steps.map((st) => fitText([{ text: st.title, bold: true }], { w, h: 0 }, [stepTitlePt], 0).heightIn)) + 0.05;
  const labelH = Math.min(TIMELINE_LABEL_H, Math.max(...slide.steps.map((st) => textHeight([{ text: st.label, bold: true }], w, 14, 0))));
  const bodyH = Math.max(0, ...slide.steps.map((st) => (st.body ? textHeight([{ text: st.body }], w, 14, 0) : 0)));
  const lineY = timelineLineY(g.bodyY, g.bodyBottom, { labelH, titleH, bodyH });
  s.addShape(ctx.pptx.ShapeType.line, { x: g.mx, y: lineY, w: g.cw, h: 0, line: { color: mix(c.ink, c.paper, 0.7), width: 1.5 } });
  slide.steps.forEach((st, i) => {
    const x = g.mx + i * step;
    const dot = 0.34;
    if (st.icon) {
      // The icon sits on a paper disc over the line, in place of the dot.
      const d = 0.5;
      s.addShape(ctx.pptx.ShapeType.ellipse, { x: x - 0.04, y: lineY - d / 2, w: d, h: d, fill: { color: c.paper }, line: { color: i % 2 ? c.accent2 : c.accent, width: 1.5 } });
      addIcon(ctx, s, st.icon, { x: x - 0.04 + 0.1, y: lineY - d / 2 + 0.1, w: d - 0.2, h: d - 0.2 }, i % 2 ? c.accent2 : c.accent, `${path}.steps[${i}].icon`);
    } else s.addShape(ctx.pptx.ShapeType.ellipse, { x, y: lineY - dot / 2, w: dot, h: dot, fill: { color: i % 2 ? c.accent2 : c.accent }, line: { color: c.paper, width: 1.5 } });
    // Room for two label lines ('2026. november | 30.'), bottom-aligned on the line.
    fixedText(ctx, s, st.label, { x, y: lineY - 0.3 - TIMELINE_LABEL_H, w, h: TIMELINE_LABEL_H }, { fontSize: 14, bold: true, color: c.accent, valign: "bottom" }, `${path}.steps[${i}].label`);
    fixedText(ctx, s, st.title, { x, y: lineY + 0.35, w, h: titleH }, { fontFace: ctx.headFont, fontSize: stepTitlePt, bold: true, color: c.ink, valign: "top" }, `${path}.steps[${i}].title`);
    if (st.body) {
      fixedText(ctx, s, st.body, { x, y: lineY + 0.45 + titleH, w, h: g.bodyBottom - lineY - 0.45 - titleH }, { fontSize: 14, color: c.muted, valign: "top" }, `${path}.steps[${i}].body`);
    }
  });
  return s;
}

// ---------------------------------------------------------------- icons

/** A bundled icon in `color`, or the caller's SVG data URI as given; null for an unknown name. */
export function iconDataUri(icon: string, color: string): string | null {
  if (/^data:image\/svg\+xml;base64,/.test(icon)) return icon;
  const paths = ICON_PATHS[icon.trim().toLowerCase()];
  if (!paths) return null;
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="96" height="96" viewBox="0 0 24 24" fill="none" stroke="#${color}" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">${paths}</svg>`;
  return `data:image/svg+xml;base64,${Buffer.from(svg).toString("base64")}`;
}

function addIcon(ctx: Ctx, s: Slide, icon: string, box: { x: number; y: number; w: number; h: number }, color: string, path: string) {
  const data = iconDataUri(icon, color);
  if (!data) {
    ctx.warn(path, `Unknown icon "${icon.slice(0, 40)}"; use a bundled name (chart, users, clock, check, target...) or an SVG data URI`);
    return;
  }
  s.addImage({ data, ...box, altText: "" });
}

// ---------------------------------------------------------------- quote, agenda, comparison, KPIs

const QUOTE_LADDER = [36, 32, 28, 24, 22] as const;

function quoteSlide(ctx: Ctx, slide: Extract<SlideSpec, { kind: "quote" }>, path: string): Slide {
  const { g, c } = ctx;
  const s = ctx.pptx.addSlide({ masterName: MASTER.plain });
  const x = g.mx + 0.9;
  const w = g.cw - 1.8;
  if (slide.title) fixedText(ctx, s, slide.title, { x, y: 0.7, w, h: 0.5 }, { fontSize: 16, bold: true, color: c.muted }, `${path}.title`);
  const box = { x, y: 2.0, w, h: 3.1 };
  const fit = fitText([{ text: slide.quote }], box, QUOTE_LADDER, 0);
  if (!fit.fits) ctx.warn(`${path}.quote`, `The quote does not fit even at ${fit.fontPt} pt; shorten it`);
  const top = box.y + Math.max(0, (box.h - fit.heightIn) / 2);
  // A large opening mark in the accent, hanging left of the text.
  s.addText("“", { x: x - 0.85, y: top - 0.55, w: 0.8, h: 1.65, fontFace: ctx.headFont, fontSize: 96, bold: true, color: c.accent, margin: 0, valign: "top", lang: ctx.lang });
  s.addText(slide.quote, { x, y: top, w, h: Math.min(box.h, fit.heightIn) + 0.1, fontFace: ctx.headFont, fontSize: fit.fontPt, color: c.ink, margin: 0, valign: "top", lang: ctx.lang });
  const by = top + Math.min(box.h, fit.heightIn) + 0.35;
  s.addShape(ctx.pptx.ShapeType.rect, { x, y: by, w: 0.6, h: 0.05, fill: { color: c.accent2 }, line: { color: c.accent2, width: 0 } });
  if (slide.attribution) fixedText(ctx, s, slide.attribution, { x, y: by + 0.2, w, h: 0.45 }, { fontSize: 18, bold: true, color: c.ink }, `${path}.attribution`);
  if (slide.role) fixedText(ctx, s, slide.role, { x, y: by + (slide.attribution ? 0.65 : 0.2), w, h: 0.4 }, { fontSize: 14, color: c.muted }, `${path}.role`);
  return s;
}

function agendaSlide(ctx: Ctx, slide: Extract<SlideSpec, { kind: "agenda" }>, path: string): Slide {
  const { g, c } = ctx;
  const s = contentSlide(ctx, slide.title, path);
  const items = slide.items.map((it) => (typeof it === "string" ? { title: it } : it));
  const anyDetail = items.some((it) => "detail" in it && it.detail);
  const rowH = Math.min(anyDetail ? 1.0 : 0.8, (g.bodyBottom - g.bodyY) / items.length);
  const top = g.bodyY + centreOffset(g.bodyBottom - g.bodyY, rowH * items.length);
  const numW = 0.9;
  items.forEach((it, i) => {
    const y = top + i * rowH;
    const dim = slide.current !== undefined && slide.current !== i;
    const color = dim ? mix(c.ink, c.paper, 0.55) : c.ink;
    const mark = dim ? mix(c.accent, c.paper, 0.55) : c.accent;
    if ("icon" in it && it.icon) addIcon(ctx, s, it.icon, { x: g.mx + 0.1, y: y + 0.08, w: 0.45, h: 0.45 }, mark, `${path}.items[${i}].icon`);
    else s.addText(String(i + 1).padStart(2, "0"), { x: g.mx, y, w: numW, h: 0.6, fontFace: ctx.headFont, fontSize: 28, bold: true, color: mark, margin: 0, valign: "top", lang: ctx.lang });
    fixedText(ctx, s, it.title, { x: g.mx + numW, y: y + 0.04, w: g.cw - numW, h: 0.5 }, { fontFace: ctx.headFont, fontSize: 22, bold: slide.current === i, color, valign: "top" }, `${path}.items[${i}].title`);
    if ("detail" in it && it.detail) fixedText(ctx, s, it.detail, { x: g.mx + numW, y: y + 0.5, w: g.cw - numW, h: Math.max(0.3, rowH - 0.55) }, { fontSize: 14, color: dim ? color : c.muted, valign: "top" }, `${path}.items[${i}].detail`);
    if (i < items.length - 1) s.addShape(ctx.pptx.ShapeType.line, { x: g.mx + numW, y: y + rowH - 0.08, w: g.cw - numW, h: 0, line: { color: mix(c.ink, c.paper, 0.88), width: 0.75 } });
  });
  return s;
}

function comparisonSlide(ctx: Ctx, slide: Extract<SlideSpec, { kind: "comparison" }>, path: string): Slide {
  const { g, c } = ctx;
  const s = contentSlide(ctx, slide.title, path);
  const n = slide.options.length;
  const critW = Math.min(4.2, g.cw * 0.34);
  const colW = (g.cw - critW) / n;
  const headH = 0.7;
  const rowH = Math.min(0.75, (g.bodyBottom - g.bodyY - headH) / slide.rows.length);
  const top = g.bodyY + centreOffset(g.bodyBottom - g.bodyY, headH + rowH * slide.rows.length);
  const light = mix(c.accent, c.paper, 0.9);
  const rule = mix(c.ink, c.paper, 0.85);
  const border: Border = { type: "solid", pt: 0.75, color: rule };
  const none = { type: "none" as const };
  const header = [
    { text: "", options: { border: [none, none, border, none] } },
    ...slide.options.map((o, i) => ({
      text: o,
      options: { bold: true, align: "center" as const, color: slide.highlight === i ? textOn(c.accent) : c.ink, fill: { color: slide.highlight === i ? c.accent : mix(c.ink, c.paper, 0.94) }, border: [none, none, border, none] },
    })),
  ];
  const rows = slide.rows.map((r) => [
    { text: r.criterion, options: { bold: true, color: c.ink, border: [none, none, border, none] } },
    ...r.values.map((v, i) => ({
      text: typeof v === "string" ? v : "",
      options: { align: "center" as const, color: c.ink, ...(slide.highlight === i ? { fill: { color: light } } : {}), border: [none, none, border, none] },
    })),
  ]);
  const longest = Math.max(...slide.rows.flatMap((r) => r.values.map((v) => (typeof v === "string" ? v : ""))).map((v) => textWidth(v, 16)), 0);
  const fontSize = longest > colW - 0.2 ? 14 : 16;
  s.addTable([header, ...rows] as never, {
    x: g.mx,
    y: top,
    w: g.cw,
    colW: [critW, ...slide.options.map(() => colW)],
    rowH: [headH, ...slide.rows.map(() => rowH)],
    fontFace: ctx.bodyFont,
    fontSize,
    valign: "middle",
    margin: [0, 0.12, 0, 0.12],
    lang: ctx.lang,
  } as never);
  // Ticks and crosses as icons over their cells: a glyph would depend on the reader's fonts.
  const mark = 0.34;
  slide.rows.forEach((r, ri) =>
    r.values.forEach((v, i) => {
      if (typeof v !== "boolean") return;
      const cx = g.mx + critW + i * colW + colW / 2;
      const cy = top + headH + ri * rowH + rowH / 2;
      addIcon(ctx, s, v ? "check" : "x", { x: cx - mark / 2, y: cy - mark / 2, w: mark, h: mark }, v ? "2E7D32" : "C62828", `${path}.rows[${ri}].values[${i}]`);
    }),
  );
  return s;
}

const KPI_LADDER = [48, 40, 34, 28] as const;
const TREND_ICON = { up: "arrow-up", down: "arrow-down", flat: "arrow-right" } as const;

function kpiSlide(ctx: Ctx, slide: Extract<SlideSpec, { kind: "kpis" }>, path: string): Slide {
  const { g, c } = ctx;
  const s = contentSlide(ctx, slide.title, path);
  const n = slide.items.length;
  const perRow = n <= 4 ? n : Math.ceil(n / 2);
  const rowsN = Math.ceil(n / perRow);
  const gap = 0.3;
  const w = (g.cw - gap * (perRow - 1)) / perRow;
  const h = Math.min(rowsN === 1 ? 3.0 : 2.4, (g.bodyBottom - g.bodyY - gap * (rowsN - 1)) / rowsN);
  const top = g.bodyY + centreOffset(g.bodyBottom - g.bodyY, rowsN * h + (rowsN - 1) * gap);
  const pad = 0.25;
  const room = w - 2 * pad;
  const widest = (pt: number) => Math.max(...slide.items.map((k) => figureWidth(k.value, pt) * BOLD_WIDTH));
  const valuePt = KPI_LADDER.find((pt) => widest(pt) <= room) ?? KPI_LADDER[KPI_LADDER.length - 1];
  if (widest(valuePt) > room) ctx.warn(`${path}.items`, `A KPI value does not fit its card even at ${valuePt} pt; shorten it or use fewer KPIs`);
  const card = mix(c.ink, c.paper, 0.95);
  slide.items.forEach((k, i) => {
    const x = g.mx + (i % perRow) * (w + gap);
    const y = top + Math.floor(i / perRow) * (h + gap);
    s.addShape(ctx.pptx.ShapeType.rect, { x, y, w, h, fill: { color: card }, line: { color: card, width: 0 } });
    s.addShape(ctx.pptx.ShapeType.rect, { x, y, w: 0.06, h, fill: { color: c.accent }, line: { color: c.accent, width: 0 } });
    let ty = y + pad;
    if (k.icon) {
      addIcon(ctx, s, k.icon, { x: x + pad, y: ty, w: 0.42, h: 0.42 }, c.accent, `${path}.items[${i}].icon`);
      ty += 0.55;
    }
    const valueH = (valuePt * FIGURE_LINE_EM) / 72;
    s.addText(k.value, { x: x + pad, y: ty, w: room, h: valueH, fontFace: ctx.headFont, fontSize: valuePt, bold: true, color: c.ink, margin: 0, valign: "top", lang: ctx.lang });
    ty += valueH + 0.05;
    fixedText(ctx, s, k.label, { x: x + pad, y: ty, w: room, h: 0.5 }, { fontSize: 14, color: c.muted, valign: "top" }, `${path}.items[${i}].label`);
    if (k.delta || k.trend) {
      const good = k.trend === "flat" || !k.trend ? undefined : k.trend === (k.good ?? "up");
      const color = good === undefined ? c.muted : good ? "2E7D32" : "C62828";
      // The arrow is an icon, not a glyph: triangles are missing from many fonts.
      const dy = y + h - pad - 0.32;
      if (k.trend) addIcon(ctx, s, TREND_ICON[k.trend], { x: x + pad, y: dy + 0.02, w: 0.28, h: 0.28 }, color, `${path}.items[${i}].trend`);
      if (k.delta) s.addText(k.delta, { x: x + pad + (k.trend ? 0.34 : 0), y: dy, w: room - 0.34, h: 0.32, fontFace: ctx.bodyFont, fontSize: 14, bold: true, color, margin: 0, valign: "middle", lang: ctx.lang });
    }
  });
  return s;
}

import {
  AlignmentType,
  Bookmark,
  BorderStyle,
  Document,
  Footer,
  Header,
  HeadingLevel,
  ImageRun,
  LevelFormat,
  LineRuleType,
  type ILevelsOptions,
  Packer,
  PageBreak,
  PageNumber,
  PageOrientation,
  Paragraph,
  type ParagraphChild,
  SequentialIdentifier,
  Tab,
  TableOfContents,
  TabStopType,
  ShadingType,
  Table,
  TableCell,
  TableLayoutType,
  TableRow,
  TextRun,
  VerticalAlignTable,
  WidthType,
} from "docx";
import { estimatePageNumbers } from "docx/layout";
import JSZip from "jszip";
import { BOLD_WIDTH, LINE_EM, textWidth, wrappedLines } from "@vatsonai/office-render";
import { type ChangeKind, type DocumentBlock, type DocumentSpec, FONT_FAMILY, type ListItem, formatMoney, listItemParts, moneyColumns, PALETTE, SPACING_SCALE, type SpecIssue, TYPE_SCALE } from "@vatsonai/office-spec";
import { finishMetadata, type Provenance } from "../metadata";
import { columnDecimals, tableColumns, withTotals } from "../pptx/compile";
import type { ImageResolver } from "../pptx/image";
import { type Change, inlineRuns, NO_DATE, paragraphMark, Review, textRuns } from "./inline";
import { type DocImage, displaySize, loadDocImage } from "./media";

// DocumentSpec to .docx. Headings use the built-in Title and Heading1..3
// styles, lists use real Word numbering (one numbering definition per list
// style, a new instance per list so each numbered list starts at 1), and one
// font covers body, headings and the theme. The language tag goes on the
// document defaults so spelling and hyphenation follow it. Review parts
// (tracked changes, comments, notes) are built in ./inline, images in ./media.
// `section` blocks cut the body into Word sections (orientation, header and
// footer each); a `toc` block is pre-filled with entries and estimated page
// numbers, and Word refreshes it on open.

export interface CompileDocumentOptions {
  /** Font when the spec names none. Default Calibri (`FONT_FAMILY`). */
  defaultFont?: string;
  /** Resolves non-`data:` image sources (https, `asset:<id>`). An unresolved image becomes a labelled placeholder and a finding. */
  resolveImage?: ImageResolver;
  /** Opt-in machine-readable provenance (custom document properties). Default off. */
  provenance?: Provenance;
}

export interface CompiledDocument {
  bytes: Uint8Array;
  /** Findings from the compile, such as an image that could not be used. */
  warnings: SpecIssue[];
}

/** Page sizes in twentieths of a point, portrait. */
const PAGE = { A4: { width: 11906, height: 16838 }, Letter: { width: 12240, height: 15840 } } as const;
const MARGIN = 1440;
const INK = PALETTE.ink;
const MUTED = PALETTE.muted;
const RULE = PALETTE.rule;
/** Headings and table headers: one dark blue, so the page has a clear hierarchy without a theme. */
const ACCENT = PALETTE.accent;
const T = TYPE_SCALE.document;
const SP = SPACING_SCALE.document;
const TITLE_RULE = { style: BorderStyle.SINGLE, size: 8, color: ACCENT, space: 6 };
const NO_LINE = { style: BorderStyle.NONE, size: 0, color: "auto" };

const BULLETS = "bullets";
const NUMBERS = "numbers";
const CLAUSES = "clauses";

/** Half-points, as Word stores font sizes. */
const pt = (n: number) => Math.round(n * 2);
const twips = (n: number) => Math.round(n * 20);

export async function compileDocument(spec: DocumentSpec, opts: CompileDocumentOptions = {}): Promise<CompiledDocument> {
  const font = spec.font ?? opts.defaultFont ?? FONT_FAMILY;
  const lang = spec.lang;
  const size = PAGE[spec.page.size ?? "A4"];
  const numberFormat = new Intl.NumberFormat(lang);
  const warnings: SpecIssue[] = [];
  const titleStyle = spec.titleStyle ?? "block";
  const design = spec.design;
  const bodySize = design?.bodySizePt ?? T.body;
  const bodyAfter = design?.paragraphAfterPt === undefined ? SPACING.after : twips(design.paragraphAfterPt);
  const bodyLine = design?.lineHeight === undefined ? SPACING.line : Math.round(design.lineHeight * 240);
  const titleAlignment = design?.titleAlignment ? ALIGN[design.titleAlignment] : undefined;
  const titleBorder = design?.titleRule === false ? undefined : { bottom: TITLE_RULE };
  const marginsPt = spec.page.marginsPt;
  const margins = {
    top: marginsPt?.top === undefined ? MARGIN : twips(marginsPt.top),
    bottom: marginsPt?.bottom === undefined ? MARGIN : twips(marginsPt.bottom),
    left: marginsPt?.left === undefined ? MARGIN : twips(marginsPt.left),
    right: marginsPt?.right === undefined ? MARGIN : twips(marginsPt.right),
  };
  const headingSpacing = (before: number, after: number) => ({
    before: design?.headingBeforePt === undefined ? before : twips(design.headingBeforePt),
    after: design?.headingAfterPt === undefined ? after : twips(design.headingAfterPt),
  });
  // Without a title on the page, a first heading that repeats it is the only place it shows: keep it.
  const blocks = titleStyle === "none" ? spec.blocks : withoutTitleHeading(spec);
  const offset = spec.blocks.length - blocks.length;

  // Images first: the body is built twice (once to count comment anchors), and fetching is the caller's.
  const images = new Map<number, DocImage>();
  for (const [i, block] of blocks.entries()) {
    if (block.kind !== "image") continue;
    const image = await loadDocImage(block.src, block.fallback, opts.resolveImage);
    if ("error" in image) warnings.push({ path: `blocks[${i + offset}].src`, severity: "warning", rule: "P2", message: image.error });
    else images.set(i, image);
  }

  const review = new Review(spec);
  const sections = splitSections(spec, blocks);
  const build = () =>
    sections.map((section) => {
      const textTwips = (section.landscape ? size.height : size.width) - margins.left - margins.right;
      const textHeightTwips = (section.landscape ? size.width : size.height) - margins.top - margins.bottom;
      const ctx: BlockCtx = { review, numberFormat, textTwips, textHeightTwips, bodyAfter, lang, images, lists: listInstances };
      const children: (Paragraph | Table | TableOfContents)[] = [];
      if (section.first && titleStyle === "cover") {
        // Title page: the block a third of the way down, then the body starts on page 2.
        // The page break ends the last cover line, so page 2 starts with the body and no empty line.
        const pageBreak = [new PageBreak()];
        children.push(
          new Paragraph({
            heading: HeadingLevel.TITLE,
            spacing: { before: Math.round(textHeightTwips * 0.3), after: SP.titleAfter * 2 },
            children: [...textRuns(review, spec.title), ...(spec.subtitle ? [] : pageBreak)],
            border: titleBorder,
          }),
        );
        if (spec.subtitle) children.push(new Paragraph({ alignment: titleAlignment, children: [...textRuns(review, spec.subtitle, { color: MUTED, size: pt(bodySize + 2) }), ...pageBreak], spacing: { before: SP.titleAfter } }));
      } else if (section.first && titleStyle === "block") {
        // Title block: the title, its metadata line (subtitle) under it, then an accent rule that closes the block.
        children.push(new Paragraph({ heading: HeadingLevel.TITLE, children: textRuns(review, spec.title), border: spec.subtitle ? undefined : titleBorder }));
        if (spec.subtitle) children.push(new Paragraph({ alignment: titleAlignment, children: textRuns(review, spec.subtitle, { color: MUTED, size: pt(bodySize + 0.5) }), spacing: { after: SP.titleAfter * 2 }, border: titleBorder }));
      }
      section.blocks.forEach(({ block, index }, k) => children.push(...blockContent(block, section.blocks[k + 1]?.block, index, ctx)));
      return { section, children, textTwips };
    });
  const listInstances = { bullet: 0, clauses: 0 };
  build();
  review.begin();
  listInstances.bullet = 0;
  listInstances.clauses = 0;
  const built = build();
  const hasToc = blocks.some((b) => b.kind === "toc");
  const hasCaption = blocks.some((b) => b.kind === "image" && b.caption);

  const doc = new Document({
    title: spec.title,
    creator: "",
    lastModifiedBy: "",
    description: "",
    theme: { fonts: { headings: font, body: font } },
    // The contents' page numbers are written in (estimatePageNumbers), so Word is not told to update
    // fields on open: that asks the reader a question about fields "that may refer to other files".
    features: spec.trackChanges?.record ? { trackRevisions: true } : undefined,
    // A layout of the body writes the contents' page numbers and the caption numbers into their fields, so they show before Word updates them.
    pageNumbers: hasToc || hasCaption ? estimatePageNumbers : undefined,
    comments: review.comments.length ? { children: review.comments } : undefined,
    styles: {
      default: {
        document: {
          run: { font, size: pt(bodySize), color: INK, language: { value: lang, eastAsia: lang } },
          // The spacing scale (6 pt after, 1.1 lines): airy enough to read, compact enough that a short policy fits its page. Widow/orphan control on.
          paragraph: { spacing: { after: bodyAfter, line: bodyLine } },
        },
        title: { run: { font, size: pt(design?.titleSizePt ?? T.title), bold: true, color: ACCENT }, paragraph: { alignment: titleAlignment, spacing: { after: SP.titleAfter } } },
        heading1: { run: { font, size: pt(design?.heading1SizePt ?? T.h1), bold: true, color: ACCENT }, paragraph: { spacing: headingSpacing(SP.headingBefore, SP.headingAfter), keepNext: true, keepLines: true } },
        heading2: { run: { font, size: pt(design?.heading2SizePt ?? T.h2), bold: true, color: ACCENT }, paragraph: { spacing: headingSpacing(SP.headingBefore - 60, SP.headingAfter - 20), keepNext: true, keepLines: true } },
        heading3: { run: { font, size: pt(design?.heading3SizePt ?? T.h3), bold: true, color: INK }, paragraph: { spacing: headingSpacing(SP.headingBefore - 80, SP.headingAfter - 40), keepNext: true, keepLines: true } },
      },
      paragraphStyles: extraStyles(font),
    },
    numbering: {
      config: [
        { reference: BULLETS, levels: levels(["•", "–"], LevelFormat.BULLET) },
        { reference: NUMBERS, levels: levels(["%1.", "%2."], LevelFormat.DECIMAL, LevelFormat.LOWER_LETTER) },
        { reference: CLAUSES, levels: clauseLevels() },
      ],
    },
    sections: built.map(({ section, children, textTwips }) => {
      const footer = footerLine(spec, section.footer, textTwips);
      // A cover page has no header or footer unless firstPage gives them.
      const first = section.firstPage ?? (titleStyle === "cover" && section.first ? {} : undefined);
      return {
        properties: {
          titlePage: first ? true : undefined,
          page: {
            size: { width: size.width, height: size.height, orientation: section.landscape ? PageOrientation.LANDSCAPE : PageOrientation.PORTRAIT },
            margin: { ...margins, header: Math.min(708, Math.floor(margins.top / 2)), footer: Math.min(708, Math.floor(margins.bottom / 2)) },
          },
        },
        // A header or footer holds at least one paragraph, as Word requires.
        headers: section.header || first ? { default: new Header({ children: [smallLine(section.header)] }), first: first ? new Header({ children: [smallLine(first.header)] }) : undefined } : undefined,
        footers: footer || first ? { default: new Footer({ children: [footer ?? smallLine()] }), first: first ? new Footer({ children: [smallLine(first.footer)] }) : undefined } : undefined,
        children,
      };
    }),
  });

  const raw = new Uint8Array(await Packer.toArrayBuffer(doc));
  return { bytes: await finishMetadata(await postPass(raw, lang), opts.provenance), warnings };
}

interface SectionPlan {
  first: boolean;
  landscape: boolean;
  header?: string;
  footer?: string;
  firstPage?: { header?: string; footer?: string };
  blocks: { block: DocumentBlock; index: number }[];
}

/** The body cut at its `section` blocks; each section takes the orientation, header and footer of the one before unless it sets its own. */
function splitSections(spec: DocumentSpec, blocks: readonly DocumentBlock[]): SectionPlan[] {
  let current: SectionPlan = { first: true, landscape: spec.page.orientation === "landscape", header: spec.header, footer: spec.footer, firstPage: spec.firstPage, blocks: [] };
  const out = [current];
  blocks.forEach((block, index) => {
    if (block.kind !== "section") {
      current.blocks.push({ block, index });
      return;
    }
    current = {
      first: false,
      landscape: block.orientation ? block.orientation === "landscape" : current.landscape,
      header: block.header ?? current.header,
      footer: block.footer ?? current.footer,
      firstPage: block.firstPage,
      blocks: [],
    };
    out.push(current);
  });
  return out;
}

/** Styles for the contents, captions, notes and definitions. */
function extraStyles(font: string) {
  const toc = (level: number) => ({
    id: `TOC${level}`,
    name: `toc ${level}`,
    basedOn: "Normal",
    next: "Normal",
    uiPriority: 39,
    paragraph: { indent: { left: 220 * (level - 1) }, spacing: { after: 60 } },
    run: { bold: level === 1 || undefined },
  });
  return [
    toc(1),
    toc(2),
    toc(3),
    { id: "TOCHeading", name: "TOC Heading", basedOn: "Normal", next: "Normal", paragraph: { spacing: { before: 280, after: 120 }, keepNext: true }, run: { font, size: pt(15), bold: true, color: INK } },
    { id: "Caption", name: "caption", basedOn: "Normal", next: "Normal", quickFormat: true, paragraph: { spacing: { before: 60, after: 200 } }, run: { size: pt(9), color: MUTED } },
    { id: "Definition", name: "Definition", basedOn: "Normal", next: "Normal", paragraph: { spacing: { after: 80 } } },
  ];
}

/** Left indent of a first-level list item's text, in twips (3/8 in). */
const LIST_INDENT = 540;

function levels(text: [string, string], format: (typeof LevelFormat)[keyof typeof LevelFormat], nested = format): ILevelsOptions[] {
  return [0, 1].map((level) => ({
    level,
    format: level === 0 ? format : nested,
    text: text[level],
    alignment: AlignmentType.LEFT,
    // The marker sits an eighth of an inch in, the text a quarter inch after it; a nested item starts under its parent's text.
    style: { paragraph: { indent: { left: LIST_INDENT + 360 * level, hanging: 360 } } },
  }));
}

/** Longest text a clause heading has: a title, not a sentence. */
const CLAUSE_HEADING_CHARS = 60;

/**
 * A top-level clause whose text is a short title (no full stop at the end)
 * followed by a sub-clause: "6. General" over "6.1 ...".
 */
export function isClauseHeading(items: readonly ListItem[], k: number): boolean {
  const { text, level } = listItemParts(items[k]!);
  const next = items[k + 1];
  if (level !== 0 || next === undefined || listItemParts(next).level === 0) return false;
  const plain = typeof text === "string" ? text : text.map((r) => (typeof r === "string" ? r : r.text)).join("");
  return plain.length <= CLAUSE_HEADING_CHARS && !/[.:;!?]$/.test(plain.trim());
}

/** Clause numbering 1, 1.1, 1.1.1: each level shows the numbers above it, at a hanging indent wide enough for them. */
function clauseLevels(): ILevelsOptions[] {
  const indent = [
    { left: 567, hanging: 567 },
    { left: 1247, hanging: 680 },
    { left: 2041, hanging: 794 },
  ];
  return indent.map((ind, level) => ({
    level,
    format: LevelFormat.DECIMAL,
    text: Array.from({ length: level + 1 }, (_, k) => `%${k + 1}`).join(".") + (level === 0 ? "." : ""),
    alignment: AlignmentType.LEFT,
    isLegalNumberingStyle: true,
    style: { paragraph: { indent: ind } },
  }));
}

/**
 * The blocks without a first heading that repeats the title: models open with
 * `# Expense policy` under the title "Expense policy", and the page shows it twice.
 */
export function withoutTitleHeading(spec: Pick<DocumentSpec, "title" | "blocks">): DocumentSpec["blocks"] {
  const [first, ...rest] = spec.blocks;
  const norm = (t: string) => t.trim().replace(/\s+/g, " ").toLowerCase();
  if (first?.kind === "heading" && rest.length > 0 && norm(first.text) === norm(spec.title)) return rest;
  return spec.blocks;
}

/** "Page {p} of {n}" per language; `{p}` and `{n}` are the page and page-count fields. */
const PAGE_OF_TOTAL: Record<string, string> = {
  en: "Page {p} of {n}",
  hu: "{p}. oldal / {n}",
  de: "Seite {p} von {n}",
  fr: "Page {p} sur {n}",
  es: "Página {p} de {n}",
  pt: "Página {p} de {n}",
  it: "Pagina {p} di {n}",
  nl: "Pagina {p} van {n}",
  pl: "Strona {p} z {n}",
  cs: "Strana {p} z {n}",
  sk: "Strana {p} z {n}",
  ro: "Pagina {p} din {n}",
  hr: "Stranica {p} od {n}",
  sl: "Stran {p} od {n}",
};

/** The page-number pattern for a language and style; null for none. */
export function pageNumberPattern(lang: string, style: DocumentSpec["pageNumbers"]): string | null {
  if (style === "none") return null;
  if (style === "page") return "{p}";
  return PAGE_OF_TOTAL[lang.split("-")[0].toLowerCase()] ?? "{p} / {n}";
}

/** Footer: the footer text on the left, the page number on the right (a right tab at the text width). */
function footerLine(spec: DocumentSpec, text: string | undefined, textTwips: number): Paragraph | null {
  const pattern = pageNumberPattern(spec.lang, spec.pageNumbers);
  if (!text && !pattern) return null;
  const parts: (string | Tab | (typeof PageNumber)[keyof typeof PageNumber])[] = [];
  // Placeholders in the footer text are marked like any other (their own runs, before the page number).
  const lead = text ? textRuns(PLAIN, text, { size: pt(9), color: MUTED }) : [];
  if (pattern) {
    if (text) parts.push(new Tab());
    for (const piece of pattern.split(/(\{[pn]\})/)) {
      if (piece === "{p}") parts.push(PageNumber.CURRENT);
      else if (piece === "{n}") parts.push(PageNumber.TOTAL_PAGES);
      else if (piece) parts.push(piece);
    }
  }
  return new Paragraph({
    alignment: text ? AlignmentType.LEFT : AlignmentType.RIGHT,
    tabStops: [{ type: TabStopType.RIGHT, position: textTwips }],
    spacing: { after: 0 },
    children: [...lead, new TextRun({ children: parts, size: pt(9), color: MUTED })],
  });
}

function smallLine(text?: string): Paragraph {
  return new Paragraph({ children: text ? textRuns(PLAIN, text, { size: pt(9), color: MUTED }) : [] });
}

/** A review with no comments or changes, for header and footer runs (placeholders marked, nothing tracked). */
const PLAIN = new Review({});

export { PLACEHOLDER_RUN } from "./inline";

const ALIGN = {
  left: AlignmentType.LEFT,
  center: AlignmentType.CENTER,
  right: AlignmentType.RIGHT,
  justify: AlignmentType.JUSTIFIED,
} as const;

const HEADING = { 1: HeadingLevel.HEADING_1, 2: HeadingLevel.HEADING_2, 3: HeadingLevel.HEADING_3 } as const;

/** Body spacing in twips, from the spacing scale: 6 pt after a paragraph, 1.1 lines; 3 pt after a list item. */
const SPACING = { after: SP.after, line: SP.line, listAfter: SP.listAfter } as const;
/** A list of up to this many items is kept on one page when it fits there. */
const KEEP_LIST_ITEMS = 6;

/**
 * List items that carry keep-with-next: every item but the last in a short
 * list (it moves whole); in a longer one the first item (so a heading above
 * never keeps only one item) and the second-last (so the last item never
 * stands alone on a page).
 */
export function keepListItems(count: number): boolean[] {
  if (count <= KEEP_LIST_ITEMS) return Array.from({ length: count }, (_, i) => i < count - 1);
  return Array.from({ length: count }, (_, i) => i === 0 || i === count - 2);
}

interface BlockCtx {
  review: Review;
  numberFormat: Intl.NumberFormat;
  textTwips: number;
  textHeightTwips: number;
  bodyAfter: number;
  lang: string;
  images: ReadonlyMap<number, DocImage>;
  /** List numbering instances: one per bullet or number list, one per run of clauses. */
  lists: { bullet: number; clauses: number };
}

const change = (kind: ChangeKind | undefined): Change | undefined => (kind ? { kind } : undefined);

/** A paragraph's content with its bookmark and whole-block comment. */
function marked(ctx: BlockCtx, children: ParagraphChild[], block: { comment?: string; bookmark?: string }): ParagraphChild[] {
  const inner = block.bookmark ? [new Bookmark({ id: block.bookmark, children })] : children;
  return ctx.review.anchor(block.comment, inner as ParagraphChild[]);
}

function blockContent(block: DocumentBlock, next: DocumentBlock | undefined, index: number, ctx: BlockCtx): (Paragraph | Table | TableOfContents)[] {
  const { review } = ctx;
  switch (block.kind) {
    case "heading": {
      const c = change(block.change);
      return [new Paragraph({ heading: HEADING[block.level], run: paragraphMark(review, c), children: marked(ctx, textRuns(review, block.text, {}, c), block) })];
    }
    case "paragraph": {
      // A paragraph that leads into a table or list ("The limits are:") stays with it.
      const c = change(block.change);
      return [
        new Paragraph({
          children: marked(ctx, inlineRuns(review, block.text, c), block),
          alignment: block.align ? ALIGN[block.align] : undefined,
          keepNext: next?.kind === "table" || next?.kind === "list" || next?.kind === "definitions" ? true : undefined,
          run: paragraphMark(review, c),
        }),
      ];
    }
    case "pageBreak":
      return [new Paragraph({ pageBreakBefore: true, children: [] })];
    case "section":
      return [];
    case "list": {
      const keep = keepListItems(block.items.length);
      let reference = block.style === "number" ? NUMBERS : BULLETS;
      let instance: number;
      if (block.style === "clauses") {
        reference = CLAUSES;
        if (block.restart) ctx.lists.clauses++;
        instance = 1000 + ctx.lists.clauses;
      } else {
        instance = ++ctx.lists.bullet;
      }
      return block.items.map((item, k) => {
        const { text, level } = listItemParts(item);
        const own = typeof item === "object" && !Array.isArray(item) ? item : undefined;
        const c = change(own?.change);
        // A clause heading ("6. General" over 6.1, 6.2): bold, and never left alone at the foot of a page.
        const heading = block.style === "clauses" && isClauseHeading(block.items, k);
        return new Paragraph({
          children: review.anchor(own?.comment, inlineRuns(review, text, c, heading ? { bold: true } : {})),
          numbering: { reference, level, instance },
          spacing: { after: block.style === "clauses" ? ctx.bodyAfter : SPACING.listAfter, ...(heading && k > 0 ? { before: ctx.bodyAfter * 2 } : {}) },
          keepLines: true,
          keepNext: keep[k] || heading ? true : undefined,
          run: paragraphMark(review, c),
        });
      });
    }
    case "table":
      return tableContent(block, ctx);
    case "toc":
      return [
        new Paragraph({ style: "TOCHeading", children: [new TextRun(block.title ?? tocTitle(ctx.lang))] }),
        new TableOfContents(block.title ?? tocTitle(ctx.lang), { hyperlink: true, headingStyleRange: `1-${block.levels}` }),
      ];
    case "image":
      return imageContent(block, ctx.images.get(index), ctx);
    case "definitions":
      return definitionsContent(block, ctx);
  }
}

/** "Contents" in the document language. */
const TOC_TITLE: Record<string, string> = {
  en: "Contents",
  hu: "Tartalomjegyzék",
  de: "Inhalt",
  fr: "Sommaire",
  es: "Índice",
  pt: "Índice",
  it: "Indice",
  nl: "Inhoud",
  pl: "Spis treści",
  cs: "Obsah",
  sk: "Obsah",
  ro: "Cuprins",
  hr: "Sadržaj",
  sl: "Kazalo",
};

export function tocTitle(lang: string): string {
  return TOC_TITLE[lang.split("-")[0]!.toLowerCase()] ?? "Contents";
}

/** Caption label per language, and whether the number comes first ("1. ábra"). */
const FIGURE: Record<string, [string, boolean?]> = {
  en: ["Figure"],
  hu: ["ábra", true],
  de: ["Abbildung"],
  fr: ["Figure"],
  es: ["Figura"],
  pt: ["Figura"],
  it: ["Figura"],
  nl: ["Figuur"],
  pl: ["Rysunek"],
  cs: ["Obrázek"],
  sk: ["Obrázok"],
  ro: ["Figura"],
  hr: ["Slika"],
  sl: ["Slika"],
};

/** The caption label ("Figure") and its order for a language. */
export function figureLabel(lang: string): { label: string; numberFirst: boolean } {
  const [label, numberFirst] = FIGURE[lang.split("-")[0]!.toLowerCase()] ?? ["Figure"];
  return { label, numberFirst: Boolean(numberFirst) };
}

/** 15 twips to a pixel at 96 to the inch. */
const TWIPS_PER_PX = 15;

function imageContent(block: Extract<DocumentBlock, { kind: "image" }>, image: DocImage | undefined, ctx: BlockCtx): Paragraph[] {
  const caption = block.caption ? captionParagraph(block.caption, ctx) : undefined;
  if (!image) {
    // Not loaded (the finding says why): a labelled stand-in keeps the place and the alt text.
    return [new Paragraph({ alignment: AlignmentType.CENTER, keepNext: Boolean(caption), children: textRuns(ctx.review, `[[Image: ${block.alt}]]`) }), ...(caption ? [caption] : [])];
  }
  const box = displaySize(image, { width: ctx.textTwips / TWIPS_PER_PX, height: ctx.textHeightTwips / TWIPS_PER_PX }, block.width);
  const altText = { name: block.alt.slice(0, 80), description: block.alt, title: block.alt.slice(0, 80) };
  const run =
    image.type === "svg"
      ? new ImageRun({ type: "svg", data: image.data, fallback: { type: image.fallback!.type, data: image.fallback!.data }, transformation: box, altText })
      : new ImageRun({ type: image.type, data: image.data, transformation: box, altText });
  const picture = new Paragraph({ alignment: AlignmentType.CENTER, keepNext: Boolean(caption), spacing: { before: 120, after: caption ? 0 : 200 }, children: marked(ctx, [run], block) });
  return caption ? [picture, caption] : [picture];
}

/** "Figure 1: text" with a SEQ field, in the built-in Caption style, so Word can list the figures. */
function captionParagraph(text: string, ctx: BlockCtx): Paragraph {
  const { label, numberFirst } = figureLabel(ctx.lang);
  const children: ParagraphChild[] = numberFirst
    ? [new SequentialIdentifier(label), new TextRun(`. ${label}: `)]
    : [new TextRun(`${label} `), new SequentialIdentifier(label), new TextRun(": ")];
  return new Paragraph({ style: "Caption", alignment: AlignmentType.CENTER, children: [...children, ...textRuns(ctx.review, text)] });
}

/** Terms in bold in a column as wide as the longest one (at most a third of the text), meanings beside them. */
function definitionsContent(block: Extract<DocumentBlock, { kind: "definitions" }>, ctx: BlockCtx): Paragraph[] {
  const widest = Math.max(...block.items.map((d) => textWidth(d.term, T.table) * BOLD_WIDTH));
  const column = Math.min(Math.round(ctx.textTwips / 3), Math.round(widest * 1440) + 288);
  return block.items.map(
    (d, k) =>
      new Paragraph({
        style: "Definition",
        indent: { left: column, hanging: column },
        tabStops: [{ type: TabStopType.LEFT, position: column }],
        keepLines: true,
        keepNext: k < block.items.length - 1 && block.items.length <= KEEP_LIST_ITEMS ? true : undefined,
        children: [...textRuns(ctx.review, d.term, { bold: true }), new TextRun({ children: [new Tab()] }), ...inlineRuns(ctx.review, d.text)],
      }),
  );
}

const DATA_CELL_X = twips(7);
/** A table of up to this many rows (header included) is kept on one page when it fits there. */
const KEEP_TABLE_ROWS = 12;

/**
 * Column widths in twips for a table `textTwips` wide: every column gets room
 * for its longest word (so no word or date breaks), and the rest goes to the
 * columns by the length of their text (the deck's `tableColumns`, measured per
 * glyph at the body size). Equal widths wrapped the long Action column of the
 * minutes while the Due column had room to spare.
 */
export function documentTableWidths(columns: readonly string[], rows: readonly string[][], textTwips: number, fontPt: number = T.body, cellX = DATA_CELL_X): number[] {
  const { colW } = tableColumns(columns, rows, textTwips / 1440, fontPt, (2 * cellX + twips(2)) / 1440);
  const widths = colW.map((w) => Math.floor(w * 1440));
  widths[widths.length - 1]! += textTwips - widths.reduce((a, b) => a + b, 0);
  return widths;
}

/** Column widths given in percent (any sum), in twips that add up to the text width. */
export function percentWidths(percent: readonly number[], textTwips: number): number[] {
  const sum = percent.reduce((a, b) => a + b, 0);
  const twips = percent.map((p) => Math.floor((p / sum) * textTwips));
  twips[twips.length - 1]! += textTwips - twips.reduce((a, b) => a + b, 0);
  return twips;
}

/**
 * Rows that carry keep-with-next. A short table (up to `KEEP_TABLE_ROWS` rows)
 * keeps every row with the next, so it moves to the next page whole instead of
 * leaving its last row there alone; a longer table may break, but its header
 * stays with the first row and its second-last row with the last one.
 */
export function keepWithNextRows(rowCount: number, compact = rowCount <= KEEP_TABLE_ROWS): boolean[] {
  if (compact) return Array.from({ length: rowCount }, (_, i) => i < rowCount - 1);
  return Array.from({ length: rowCount }, (_, i) => i === 0 || i === rowCount - 2);
}

function tableContent(given: Extract<DocumentBlock, { kind: "table" }>, ctx: BlockCtx): (Paragraph | Table)[] {
  const { numberFormat, textTwips, textHeightTwips, review, lang } = ctx;
  const block = withTotals(given, lang);
  const n = block.columns.length;
  const numeric = block.columns.map((_, c) => block.rows.some((r) => typeof r[c] === "number"));
  const align = (c: number) => ALIGN[block.align?.[c] ?? (numeric[c] ? "right" : "left")];
  const line = { style: BorderStyle.SINGLE, size: 4, color: RULE };
  const money = moneyColumns(block.columns, block.rows, block.currency);
  const decimals = columnDecimals(block.rows, n);
  const format = (v: string | number | null, c: number) =>
    v === null ? "" : typeof v === "number" ? (money[c] ? formatMoney(v, money[c]!, lang, decimals[c]) : numberFormat.format(v)) : v;
  const text = block.rows.map((row) => Array.from({ length: n }, (_, c) => format(row[c] ?? null, c)));
  const plain = block.header === false;
  const fontPt = plain ? T.table : T.body;
  const cellX = plain ? SP.cellX : DATA_CELL_X;
  const cellY = plain ? SP.cellY : twips(2.5);
  const totalRow = block.highlightLastRow ? text.length : -1;
  const widthRows = text.map((row, r) =>
    r === totalRow - 1 ? row.map((value, c) => numeric[c] ? value : value.replace(/\s+/g, "\n")) : row,
  );
  const widths = block.widths?.length === n ? percentWidths(block.widths, textTwips) : documentTableWidths(block.columns, widthRows, textTwips, fontPt, cellX);
  const horizontalPadding = widths.map((width) => Math.min(cellX, Math.floor(width / 4)));
  const cell = (value: string, c: number, header: boolean, total: boolean, wholeRow: boolean, rowChange?: Change) =>
    new TableCell({
      children: [
        new Paragraph({
          alignment: align(c),
          spacing: { after: 0, line: 240 },
          run: paragraphMark(review, rowChange),
          children: textRuns(review, value, { bold: header || total || undefined, color: header ? PALETTE.onAccent : undefined, size: pt(fontPt) }, rowChange),
        }),
      ],
      // Header row: white bold on the accent, so the table reads as a table at a glance; a totals row is bold on the surface tint over a dark rule.
      shading: header ? { type: ShadingType.CLEAR, color: "auto", fill: ACCENT } : total ? { type: ShadingType.CLEAR, color: "auto", fill: PALETTE.surface } : undefined,
      borders: total ? { top: { style: BorderStyle.SINGLE, size: 12, color: ACCENT } } : undefined,
      margins: { top: cellY, bottom: cellY, left: horizontalPadding[c]!, right: horizontalPadding[c]! },
      verticalAlign: plain || !wholeRow ? undefined : VerticalAlignTable.CENTER,
      width: { size: widths[c]!, type: WidthType.DXA },
    });
  const rows = [block.columns, ...text];
  const lineHeight = twips(fontPt * LINE_EM);
  const heights = rows.map((row, r) => {
    const bold = (!plain && r === 0) || r === totalRow;
    const lines = Math.max(...row.map((value, c) => wrappedLines(value, (widths[c]! - 2 * horizontalPadding[c]!) / 1440, fontPt, bold || value.includes("[["))));
    return lines * lineHeight + 2 * cellY;
  });
  const headerHeight = plain ? 0 : heights[0]!;
  const captionHeight = block.caption ? twips(T.small * LINE_EM) * wrappedLines(block.caption, textTwips / 1440, T.small) + 80 : 0;
  const compact = rows.length <= KEEP_TABLE_ROWS && heights.reduce((sum, height) => sum + height, captionHeight) <= textHeightTwips / 2;
  const keep = keepWithNextRows(rows.length, compact);
  // A caption stays with the last row.
  if (block.caption) keep[rows.length - 1] = true;

  const table = new Table({
    width: { size: textTwips, type: WidthType.DXA },
    columnWidths: widths,
    layout: TableLayoutType.FIXED,
    // Rules between rows only: no verticals and no outer frame, so the columns read by their alignment.
    // A layout table (header: false) has no rules at all.
    borders: plain
      ? { top: NO_LINE, bottom: NO_LINE, left: NO_LINE, right: NO_LINE, insideHorizontal: NO_LINE, insideVertical: NO_LINE }
      : { top: line, bottom: line, left: NO_LINE, right: NO_LINE, insideHorizontal: line, insideVertical: NO_LINE },
    rows: rows.map((row, r) => {
      const header = r === 0 && !plain;
      const rowChange = r === 0 ? undefined : change(block.rowChanges?.[r - 1] ?? undefined);
      const height = heights[r]! + (header ? 0 : headerHeight);
      const nextHeight = heights[r + 1] ?? captionHeight;
      const cantSplit = header || height + lineHeight <= textHeightTwips;
      return new TableRow({
        tableHeader: header || undefined,
        cantSplit,
        keepNext: keep[r] && height + nextHeight + lineHeight <= textHeightTwips,
        ...paragraphMark(review, rowChange),
        children: row.map((value, c) => cell(value, c, header, r === totalRow, cantSplit, rowChange)),
      });
    }),
  });
  const out: (Paragraph | Table)[] = [table];
  if (block.caption) {
    out.push(new Paragraph({ children: textRuns(review, block.caption, { size: pt(T.small), color: MUTED, italics: true }), spacing: { before: 80 } }));
  } else {
    // A paragraph after a table keeps the next table or heading from fusing with it.
    out.push(new Paragraph({ children: [], spacing: { before: 0, after: 0, line: twips(2), lineRule: LineRuleType.EXACT } }));
  }
  return out;
}

/** The stand-in date of an undated change or comment, as written ("1900-01-01T00:00:00Z" or with ".000Z"), any attribute prefix. */
const NO_DATE_PREFIX = NO_DATE.slice(0, 19);
const NO_DATE_ATTRIBUTE = new RegExp(` [\\w]+:date(?:Utc)?="${NO_DATE_PREFIX}(?:\\.000)?Z"`, "g");

/**
 * Removes the empty author fields the library writes and records the language
 * in the core properties (`finishMetadata` clears the app properties).
 */
async function postPass(bytes: Uint8Array, lang: string): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes);
  const core = zip.file("docProps/core.xml");
  if (core) {
    let xml = await core.async("string");
    xml = xml
      .replace(/<dc:creator\s*\/>|<dc:creator>[^<]*<\/dc:creator>/g, "")
      .replace(/<cp:lastModifiedBy\s*\/>|<cp:lastModifiedBy>[^<]*<\/cp:lastModifiedBy>/g, "")
      .replace(/<dc:description\s*\/>|<dc:description>[^<]*<\/dc:description>/g, "");
    if (!/<dc:language>/.test(xml)) xml = xml.replace("</cp:coreProperties>", `<dc:language>${lang}</dc:language></cp:coreProperties>`);
    zip.file("docProps/core.xml", xml);
  }
  // Widow/orphan control for every paragraph (the style API cannot set it): first in pPr, before spacing.
  const styles = zip.file("word/styles.xml");
  if (styles) {
    const xml = await styles.async("string");
    if (!/<w:pPrDefault>\s*<w:pPr>\s*<w:widowControl\/>/.test(xml)) {
      zip.file("word/styles.xml", xml.replace(/<w:pPrDefault>(\s*)<w:pPr>/, "<w:pPrDefault>$1<w:pPr><w:widowControl/>").replace(/<w:pPrDefault\/>/, "<w:pPrDefault><w:pPr><w:widowControl/></w:pPr></w:pPrDefault>"));
    }
  }
  // Changes without a date: drop the stand-in date (w:date is optional).
  for (const name of Object.keys(zip.files).filter((n) => /^word\/[^/]+\.xml$/.test(n))) {
    const xml = await zip.file(name)!.async("string");
    if (xml.includes(NO_DATE_PREFIX)) zip.file(name, xml.replace(NO_DATE_ATTRIBUTE, ""));
  }
  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}

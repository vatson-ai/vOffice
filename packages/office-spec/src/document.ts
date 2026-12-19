import { z } from "zod";
import { LocaleSchema } from "./common";

// DocumentSpec: what the model emits for a .docx deliverable. A flat list of
// blocks (headings, paragraphs, lists, tables, page breaks). Styles, numbering
// and page layout belong to the compiler: headings become real heading styles,
// lists become real Word numbering, so the file stays editable in Word.

const Text = z.string().min(1).max(4000);

/** A comment id, a bookmark name: letters, digits and "_" (Word's bookmark rule: a letter first, 40 at most). */
const RefId = z.string().min(1).max(40).regex(/^[A-Za-z][A-Za-z0-9_]*$/, "Ids start with a letter and use letters, digits and '_'");
const Who = z.string().min(1).max(80);
const When = z
  .string()
  .regex(/^\d{4}-\d{2}-\d{2}(T\d{2}:\d{2}(:\d{2}(\.\d+)?)?(Z|[+-]\d{2}:\d{2})?)?$/, "Dates are ISO 8601, e.g. 2026-11-22 or 2026-11-22T10:30:00Z");

/** A tracked change on a whole paragraph, heading, list item or table row. */
export const ChangeKindSchema = z.enum(["insert", "delete"]);
export type ChangeKind = z.infer<typeof ChangeKindSchema>;

/** A run of text with optional emphasis. A plain string is a run without emphasis. A "\n" in any text is a line break (an address, a signature block). */
export const RunSchema = z.union([
  Text,
  z
    .object({
      text: Text,
      bold: z.boolean().optional(),
      italic: z.boolean().optional(),
      underline: z.boolean().optional(),
      link: z
        .string()
        .max(2000)
        .regex(/^(https?:\/\/|mailto:)\S+$/, "A link is an https://, http:// or mailto: address")
        .optional()
        .describe("Makes this run a hyperlink to the address (https://... or mailto:...)"),
      placeholder: z
        .boolean()
        .optional()
        .describe("A stand-in the brief did not give, shown highlighted in brackets. In any text, [[Name]] marks one too."),
      ins: z.boolean().optional().describe("Tracked insertion"),
      del: z.boolean().optional().describe("Tracked deletion"),
      was: z
        .object({ bold: z.boolean().optional(), italic: z.boolean().optional() })
        .strict()
        .optional()
        .describe("Tracked formatting change: the formatting before it"),
      author: Who.optional().describe("Author of this run's change; default trackChanges.author"),
      date: When.optional(),
      comment: RefId.optional().describe("Id of a comment in `comments` anchored to this run; runs in a row with one id form one range"),
      footnote: z.string().min(1).max(2000).optional().describe("Footnote text, its mark placed after this run"),
      endnote: z.string().min(1).max(2000).optional().describe("Endnote text, its mark placed after this run"),
    })
    .strict(),
]);
export type Run = z.infer<typeof RunSchema>;

/** Inline content: one string, or runs that mix bold and italic parts. */
export const InlineSchema = z.union([Text, z.array(RunSchema).min(1).max(200)]);
export type Inline = z.infer<typeof InlineSchema>;


/** Optional parts every text block may carry: a whole-block tracked change, a comment anchor, a bookmark. */
const BlockMarks = {
  change: ChangeKindSchema.optional().describe("Tracked insertion or deletion of the whole block"),
  comment: RefId.optional().describe("Id of a comment in `comments` anchored to the whole block"),
  bookmark: RefId.optional().describe("Bookmark name on the block"),
};

export const HeadingBlockSchema = z
  .object({
    kind: z.literal("heading"),
    level: z.union([z.literal(1), z.literal(2), z.literal(3)]),
    text: z.string().min(1).max(200),
    ...BlockMarks,
  })
  .strict();

export const ParagraphBlockSchema = z
  .object({
    kind: z.literal("paragraph"),
    text: InlineSchema,
    align: z.enum(["left", "center", "right", "justify"]).optional(),
    ...BlockMarks,
  })
  .strict();

export const ListItemSchema = z.union([
  InlineSchema,
  z
    .object({
      text: InlineSchema,
      level: z.number().int().min(0).max(2).default(0).describe("0 = top level, 1 = nested once, 2 = twice (clauses only)"),
      change: ChangeKindSchema.optional(),
      comment: RefId.optional(),
    })
    .strict(),
]);
export type ListItem = z.infer<typeof ListItemSchema>;

export const ListBlockSchema = z
  .object({
    kind: z.literal("list"),
    style: z
      .enum(["bullet", "number", "clauses"])
      .default("bullet")
      .describe('"clauses" numbers 1, 1.1, 1.1.1 and continues through the document'),
    items: z.array(ListItemSchema).min(1).max(200),
    restart: z.boolean().optional().describe("Clauses only: start again at 1"),
  })
  .strict();

const TableCellSchema = z.union([z.string().max(1000), z.number(), z.null()]);

export const TableBlockSchema = z
  .object({
    kind: z.literal("table"),
    columns: z.array(z.string().min(1).max(120)).min(1).max(12).describe("Header row (with header: false, the first row)"),
    rows: z.array(z.array(TableCellSchema)).min(1).max(500),
    header: z
      .boolean()
      .optional()
      .describe("false: a layout table with no header and no rules; `columns` is its first ordinary row. For To/From/Date blocks, signature blocks, label-value pairs. Default true"),
    widths: z
      .array(z.number().min(1).max(100))
      .optional()
      .describe("Column widths in percent of the text width, one per column (e.g. [30, 70]); default from the content"),
    align: z.array(z.enum(["left", "center", "right"])).optional().describe("Per-column alignment; numbers default right"),
    caption: z.string().max(200).optional().describe("One short line under the table: source, assumption or how to read it"),
    total: z
      .union([z.boolean(), z.string().min(1).max(40)])
      .optional()
      .describe("Adds a totals row the compiler computes: figure columns summed, a placeholder column gets [[Total <column>]]. A string is the row label"),
    currency: z.string().min(1).max(8).optional().describe("Money columns: ISO code (EUR, USD) or symbol; number cells show it in the document language's format, e.g. 1.200 €"),
    rowChanges: z
      .array(z.union([ChangeKindSchema, z.null()]))
      .optional()
      .describe("Tracked insertion or deletion per body row, null for unchanged"),
  })
  .strict();

export const TocBlockSchema = z
  .object({
    kind: z.literal("toc"),
    title: z.string().min(1).max(80).optional().describe('Heading above the table; default "Contents" in the document language'),
    levels: z.union([z.literal(1), z.literal(2), z.literal(3)]).default(3).describe("Heading levels it lists"),
  })
  .strict();

export const ImageBlockSchema = z
  .object({
    kind: z.literal("image"),
    src: z.string().min(1).describe("data: URI (PNG, JPEG or SVG), https URL or asset:<id> the caller resolves"),
    alt: z.string().min(1).max(255).describe("Alt text, required for accessibility"),
    width: z.number().min(10).max(100).optional().describe("Percent of the text width; default the image's own size, at most the text width"),
    caption: z.string().min(1).max(300).optional().describe('Caption under the image, numbered "Figure 1: ..."'),
    fallback: z.string().min(1).optional().describe("SVG only: PNG data: URI for applications that cannot show SVG; drawn from the SVG when omitted"),
    bookmark: RefId.optional(),
  })
  .strict();

const SectionTextSchema = z
  .object({
    header: z.string().max(200).optional(),
    footer: z.string().max(200).optional(),
  })
  .strict();

export const SectionBlockSchema = z
  .object({
    kind: z.literal("section"),
    orientation: z.enum(["portrait", "landscape"]).optional().describe("Default: the orientation of the section before"),
    header: z.string().max(200).optional().describe("Default: the header of the section before"),
    footer: z.string().max(200).optional().describe("Default: the footer of the section before"),
    firstPage: SectionTextSchema.optional().describe("A different first page of the section (blank when the text is omitted)"),
  })
  .strict();

export const DefinitionsBlockSchema = z
  .object({
    kind: z.literal("definitions"),
    items: z
      .array(z.object({ term: z.string().min(1).max(120), text: InlineSchema }).strict())
      .min(1)
      .max(200),
  })
  .strict();

export const PageBreakBlockSchema = z.object({ kind: z.literal("pageBreak") }).strict();

export const DocumentBlockSchema = z.discriminatedUnion("kind", [
  HeadingBlockSchema,
  ParagraphBlockSchema,
  ListBlockSchema,
  TableBlockSchema,
  PageBreakBlockSchema,
  TocBlockSchema,
  ImageBlockSchema,
  SectionBlockSchema,
  DefinitionsBlockSchema,
]);
export type DocumentBlock = z.output<typeof DocumentBlockSchema>;
export type DocumentBlockKind = DocumentBlock["kind"];

const MarginPt = z.number().min(36).max(144).optional();

export const PageSetupSchema = z
  .object({
    size: z.enum(["A4", "Letter"]).optional().describe("Default: Letter for en-US, A4 for every other locale"),
    orientation: z.enum(["portrait", "landscape"]).default("portrait"),
    marginsPt: z
      .object({ top: MarginPt, bottom: MarginPt, left: MarginPt, right: MarginPt })
      .strict()
      .optional()
      .describe("Page margins in points (72 pt = 1 inch), measured from each edge in portrait and landscape sections. Each omitted edge defaults to 72 pt."),
  })
  .strict();

const HeadingSizePt = z.number().min(10).max(36).optional();

export const DocumentDesignSchema = z
  .object({
    bodySizePt: z.number().min(9).max(16).optional().describe("Body text size in points. Default: 11 pt."),
    titleSizePt: z.number().min(16).max(48).optional().describe("Block or cover title size in points. Default: 24 pt."),
    heading1SizePt: HeadingSizePt.describe("Level 1 heading size in points. Default: 15 pt."),
    heading2SizePt: HeadingSizePt.describe("Level 2 heading size in points. Default: 12.5 pt."),
    heading3SizePt: HeadingSizePt.describe("Level 3 heading size in points. Default: 11 pt."),
    lineHeight: z.number().min(1).max(1.8).optional().describe("Default paragraph line spacing as a multiple of single spacing. Default: 1."),
    paragraphAfterPt: z.number().min(0).max(24).optional().describe("Space after a body paragraph in points. Default: 6 pt."),
    headingBeforePt: z.number().min(0).max(36).optional().describe("Space before headings in points. Applies the same value to levels 1 to 3."),
    headingAfterPt: z.number().min(0).max(24).optional().describe("Space after headings in points. Applies the same value to levels 1 to 3."),
    titleAlignment: z.enum(["left", "center"]).optional().describe("Alignment of the block or cover title and subtitle. Default: left."),
    titleRule: z.boolean().optional().describe("Show the accent rule on the block or cover title area. Default: true."),
  })
  .strict();

const CommentText = z.string().min(1).max(2000);

export const CommentReplySchema = z
  .object({
    author: Who,
    initials: z.string().min(1).max(9).optional(),
    date: When.optional(),
    text: CommentText,
  })
  .strict();

export const CommentSchema = z
  .object({
    id: RefId.describe("Referenced by `comment` on a run or block"),
    author: Who,
    initials: z.string().min(1).max(9).optional().describe("Default: from the author's name"),
    date: When.optional(),
    text: CommentText,
    resolved: z.boolean().optional(),
    replies: z.array(CommentReplySchema).max(50).optional(),
  })
  .strict();
export type DocumentComment = z.infer<typeof CommentSchema>;

export const TrackChangesSchema = z
  .object({
    author: Who.describe("Author of the tracked changes"),
    date: When.optional(),
    record: z.boolean().optional().describe("Turn on Track Changes in Word, so later edits are tracked too"),
  })
  .strict();

export const DocumentSpecSchema = z
  .object({
    version: z.literal(1).default(1),
    lang: LocaleSchema.default("en-US"),
    title: z.string().min(1).max(200).describe("Document title in sentence case: the first line and the file's title property"),
    subtitle: z.string().max(300).optional(),
    titleStyle: z
      .enum(["block", "cover", "none"])
      .optional()
      .describe('"block" (default): the title and subtitle at the top of page 1. "cover": a title page on its own (title lower on the page, then a page break; no header or footer on it unless firstPage says). "none": no title on the page (a letter, a memo): `title` names the file only'),
    font: z.string().min(1).max(64).optional().describe("One font for body and headings; default Calibri"),
    design: DocumentDesignSchema.optional().describe("Optional Word typography, paragraph spacing, heading spacing and title presentation."),
    page: PageSetupSchema.prefault({}),
    header: z.string().max(200).optional().describe("Text at the top of every page"),
    footer: z.string().max(200).optional().describe("Text at the bottom of every page"),
    pageNumbers: z
      .enum(["pageOfTotal", "page", "none"])
      .default("pageOfTotal")
      .describe('Page numbers at the bottom right, in the document language: "Page 2 of 5" (default), "2", or none'),
    firstPage: SectionTextSchema.optional().describe("A different first page (a cover): its own header and footer, blank when omitted"),
    comments: z.array(CommentSchema).max(500).optional(),
    trackChanges: TrackChangesSchema.optional().describe("Author and date of the ins/del/change marks"),
    blocks: z.array(DocumentBlockSchema).min(1).max(2000),
  })
  .strict();

export type DocumentSpec = z.output<typeof DocumentSpecSchema>;
export type DocumentSpecInput = z.input<typeof DocumentSpecSchema>;

/** Plain text of inline content. */
export function inlineText(inline: Inline): string {
  return typeof inline === "string" ? inline : inline.map((r) => (typeof r === "string" ? r : r.text)).join("");
}

/** Text and nesting level of a list item. */
export function listItemParts(item: ListItem): { text: Inline; level: number } {
  if (typeof item === "string" || Array.isArray(item)) return { text: item, level: 0 };
  return { text: item.text, level: item.level };
}

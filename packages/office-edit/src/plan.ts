import { DocumentBlockSchema, InlineSchema, SheetSchema, SlideSchema, DeckChartSchema } from "@vatsonai/office-spec";
import { z } from "zod";

// EditPlan: a list of edit ops for one file, as JSON a model can write. Ops
// run in order on the result of the ones before; the plan is all or nothing.

const Hex = z.string().regex(/^#?[0-9A-Fa-f]{6}$/, "Hex colour RRGGBB").transform((s) => s.replace(/^#/, "").toUpperCase());

// Workbook ----------------------------------------------------------------------

const CellValue = z.union([z.string().max(32_767), z.number(), z.boolean(), z.null()]);

export const CellStylePatchSchema = z
  .object({
    bold: z.boolean().optional(),
    italic: z.boolean().optional(),
    numberFormat: z.string().min(1).max(255).optional().describe("Excel format code, e.g. #,##0.00, 0.0%, yyyy-mm-dd"),
    color: Hex.optional().describe("Font colour RRGGBB"),
    fill: Hex.optional().describe("Solid fill RRGGBB"),
    align: z.enum(["left", "center", "right"]).optional(),
    wrap: z.boolean().optional(),
  })
  .strict();

/** A cell: an A1 ref, or a column header and a row label to look up. */
const CellTarget = {
  ref: z.string().regex(/^\$?[A-Za-z]{1,3}\$?\d+$/).optional().describe("A1 ref, e.g. B4"),
  column: z.string().min(1).max(255).optional().describe("Header text of the column, instead of ref"),
  row: z.union([z.string().min(1).max(255), z.number().int().min(1)]).optional().describe("Row label text (or row number), with column"),
};

const SetCell = z
  .object({
    op: z.literal("set_cell"),
    sheet: z.string().min(1).max(31),
    ...CellTarget,
    value: CellValue.optional().describe("Number, text, true/false, or null to clear. YYYY-MM-DD text becomes a date"),
    formula: z.string().min(1).max(8192).optional().describe("Formula with or without =, English names, commas"),
    style: CellStylePatchSchema.optional(),
  })
  .strict();

const RowCells = z.array(z.union([CellValue, z.object({ formula: z.string().min(1).max(8192) }).strict()])).max(500);

const InsertRows = z
  .object({
    op: z.literal("insert_rows"),
    sheet: z.string().min(1).max(31),
    before: z.union([z.number().int().min(1), z.string().min(1).max(255)]).optional().describe("Row number or row label the new rows go above"),
    after: z.union([z.number().int().min(1), z.string().min(1).max(255)]).optional().describe("Row number or row label the new rows go below"),
    count: z.number().int().min(1).max(1000).optional().describe("Default: the number of rows in values, or 1"),
    values: z.array(RowCells).max(1000).optional().describe("Cells of each new row, from column A (or startColumn)"),
    startColumn: z.string().regex(/^[A-Za-z]{1,3}$/).optional(),
    copyStyle: z.boolean().default(true).describe("New rows take the formats and formulas of the row above"),
  })
  .strict();

const DeleteRows = z
  .object({
    op: z.literal("delete_rows"),
    sheet: z.string().min(1).max(31),
    row: z.union([z.number().int().min(1), z.string().min(1).max(255)]).describe("First row to delete: number or row label"),
    count: z.number().int().min(1).max(10_000).default(1),
  })
  .strict();

const AddSheet = z
  .object({
    op: z.literal("add_sheet"),
    sheet: SheetSchema.describe("A sheet from WorkbookSpec"),
    position: z.number().int().min(1).optional().describe("1-based tab position; default last"),
  })
  .strict();

const RenameSheet = z
  .object({ op: z.literal("rename_sheet"), sheet: z.string().min(1).max(31), to: z.string().min(1).max(31) })
  .strict();

const UpdateWorkbookChart = z
  .object({
    op: z.literal("update_chart"),
    sheet: z.string().min(1).max(31).describe("Sheet that holds the chart"),
    chart: z.union([z.number().int().min(1), z.string().min(1).max(200)]).default(1).describe("1-based chart on the sheet, or its title"),
    title: z.string().min(1).max(200).optional().describe("New chart title"),
    categories: z.string().min(1).max(300).optional().describe('Category labels: an A1 range ("A4:A9", "Data!A4:A9") or a column header'),
    series: z
      .array(
        z
          .object({
            values: z.string().min(1).max(300).describe('An A1 range ("C4:C9") or a column header ("Sign-ups"): that column over the rows the old series covered'),
            name: z.string().min(1).max(200).optional().describe("Series name in the legend; default the column header"),
          })
          .strict(),
      )
      .min(1)
      .max(20)
      .optional()
      .describe("New series in order, replacing the chart's; series left over are removed. Colours and axes stay"),
  })
  .strict();

const SetRange = z
  .object({
    op: z.literal("set_range"),
    sheet: z.string().min(1).max(31),
    ref: z.string().regex(/^\$?[A-Za-z]{1,3}\$?\d+$/).describe("Top-left cell, e.g. B4"),
    values: z.array(RowCells).min(1).max(1000).describe("Rows of cells from ref rightwards and down: values, null to skip a cell, or { formula }"),
    style: CellStylePatchSchema.optional().describe("Applied to every cell written"),
  })
  .strict();

const SetColumnWidth = z
  .object({
    op: z.literal("set_column_width"),
    sheet: z.string().min(1).max(31),
    columns: z.string().regex(/^\$?[A-Za-z]{1,3}(?::\$?[A-Za-z]{1,3})?$/).describe('A column or a range of columns: "B" or "B:D"'),
    width: z.number().min(0.5).max(255).describe("Width in characters, as Excel shows it (default columns are about 8.4)"),
  })
  .strict();

const DeleteSheet = z.object({ op: z.literal("delete_sheet"), sheet: z.string().min(1).max(31) }).strict();

export const WorkbookEditOpSchema = z.discriminatedUnion("op", [SetCell, SetRange, InsertRows, DeleteRows, AddSheet, RenameSheet, DeleteSheet, SetColumnWidth, UpdateWorkbookChart]);
export type WorkbookEditOp = z.output<typeof WorkbookEditOpSchema>;

export const WorkbookEditPlanSchema = z
  .object({
    ops: z.array(WorkbookEditOpSchema).min(1).max(500),
    recalc: z.enum(["auto", "never"]).default("auto").describe("auto: refresh formula results with LibreOffice when installed"),
  })
  .strict();
export type WorkbookEditPlan = z.output<typeof WorkbookEditPlanSchema>;
export type WorkbookEditPlanInput = z.input<typeof WorkbookEditPlanSchema>;

// Document ---------------------------------------------------------------------

export const ParagraphAnchorSchema = z
  .object({
    heading: z.string().min(1).max(500).optional().describe("Heading text (exact, case-insensitive; a unique start also matches)"),
    text: z.string().min(1).max(500).optional().describe("Text the paragraph contains"),
    index: z.number().int().min(1).optional().describe("1-based paragraph number in the body"),
    occurrence: z.number().int().min(1).default(1).describe("Which match, when several"),
  })
  .strict()
  .refine((a) => [a.heading, a.text, a.index].filter((x) => x !== undefined).length === 1, "Give exactly one of heading, text or index");
export type ParagraphAnchor = z.output<typeof ParagraphAnchorSchema>;

const ReplaceText = z
  .object({
    op: z.literal("replace_text"),
    find: z.string().min(1).max(2000),
    replace: z.string().max(4000),
    all: z.boolean().default(true),
    matchCase: z.boolean().default(true),
    within: z.string().max(500).optional().describe("Only inside the section under this heading"),
  })
  .strict();

const FillPlaceholders = z
  .object({
    op: z.literal("fill_placeholders"),
    values: z.record(z.string().min(1).max(200), z.string().max(4000)).describe("Name -> text, fills {{Name}} and [[Name]]"),
  })
  .strict();

const InsertBlocks = z
  .object({
    op: z.literal("insert_blocks"),
    anchor: ParagraphAnchorSchema.optional().describe("Default: the end of the document"),
    position: z.enum(["before", "after", "section_end"]).default("after").describe("section_end: after the last block of the anchor heading's section"),
    blocks: z.array(DocumentBlockSchema).min(1).max(200).describe("DocumentSpec blocks"),
  })
  .strict();

const DeleteSection = z
  .object({ op: z.literal("delete_section"), heading: z.string().min(1).max(500), occurrence: z.number().int().min(1).default(1) })
  .strict();

const DeleteParagraph = z
  .object({ op: z.literal("delete_paragraph"), anchor: ParagraphAnchorSchema })
  .strict();

const RemovePageBreak = z
  .object({
    op: z.literal("remove_page_break"),
    paragraph: z.number().int().min(1).describe("1-based body paragraph number from a current preview. The paragraph must contain only a manual page break."),
  })
  .strict();

const ReplaceParagraph = z
  .object({ op: z.literal("replace_paragraph"), anchor: ParagraphAnchorSchema, text: InlineSchema.describe("New text; keeps the paragraph's style and its first run's formatting") })
  .strict();

const AddTableRow = z
  .object({
    op: z.literal("add_table_row"),
    after: z.string().min(1).max(500).describe("Text of the first cell of the row the new row goes under; a merged first cell counts with all its rows"),
    table: z.string().min(1).max(500).optional().describe("Text in the table, when several tables have such a row"),
    values: z.array(z.union([z.string().max(2000), z.number(), z.null()])).min(1).max(30).describe("Cell texts from the left; the row takes the look of the row above. null in a merged column adds the row to the merged cell"),
  })
  .strict();

const AddComment = z
  .object({
    op: z.literal("add_comment"),
    on: z.string().min(1).max(500).describe("Text the comment is about, as it appears in a paragraph"),
    text: z.string().min(1).max(4000).describe("The comment"),
    author: z.string().min(1).max(100).optional().describe("Default: the track author"),
    initials: z.string().min(1).max(9).optional(),
    occurrence: z.number().int().min(1).default(1).describe("Which occurrence of the text, when it appears more than once"),
  })
  .strict();

export const DocumentEditOpSchema = z.discriminatedUnion("op", [ReplaceText, FillPlaceholders, InsertBlocks, DeleteSection, DeleteParagraph, RemovePageBreak, ReplaceParagraph, AddTableRow, AddComment]);
export type DocumentEditOp = z.output<typeof DocumentEditOpSchema>;

export const TrackChangesSchema = z
  .object({
    author: z.string().min(1).max(100),
    date: z.string().datetime({ offset: true }).optional().describe("ISO date-time; default now"),
  })
  .strict();

export const DocumentEditPlanSchema = z
  .object({
    ops: z.array(DocumentEditOpSchema).min(1).max(500),
    track: TrackChangesSchema.optional().describe("Record the edits as tracked changes by this author"),
  })
  .strict();
export type DocumentEditPlan = z.output<typeof DocumentEditPlanSchema>;
export type DocumentEditPlanInput = z.input<typeof DocumentEditPlanSchema>;

// Deck -------------------------------------------------------------------------

const SlideRef = z.union([z.number().int().min(1), z.string().min(1).max(200)]).describe("1-based slide number, or text of the slide title");

const ShapeRef = z
  .object({
    placeholder: z.enum(["title", "subtitle", "body", "footer", "date", "slideNumber"]).optional(),
    name: z.string().min(1).max(200).optional().describe("Shape name as the outline shows it"),
    text: z.string().min(1).max(500).optional().describe("Text the shape contains"),
    index: z.number().int().min(1).optional().describe("1-based text shape number on the slide (body placeholders: 1 = first)"),
  })
  .strict()
  .refine((s) => [s.placeholder, s.name, s.text].filter((x) => x !== undefined).length === 1 || (s.index !== undefined && s.name === undefined && s.text === undefined), "Give one of placeholder, name or text (index picks among several)");

const Paragraph = z.union([z.string().max(2000), z.object({ text: z.string().max(2000), level: z.number().int().min(0).max(4).default(0) }).strict()]);

const DeckReplaceText = z
  .object({
    op: z.literal("replace_text"),
    find: z.string().min(1).max(2000),
    replace: z.string().max(4000),
    slide: SlideRef.optional().describe("Default: every slide"),
    matchCase: z.boolean().default(true),
    notes: z.boolean().default(false).describe("Also replace in speaker notes"),
  })
  .strict();

const SetShapeText = z
  .object({
    op: z.literal("set_text"),
    slide: SlideRef,
    shape: ShapeRef,
    text: z.union([z.string().max(4000), z.array(Paragraph).min(1).max(40)]).describe("New text; an array gives one paragraph each"),
  })
  .strict();

const FitTextBox = z
  .object({
    op: z.literal("fit_text_box"),
    slide: SlideRef,
    shapeId: z.number().int().min(1).describe("Slide-local numeric shape ID from preview_file"),
  })
  .strict();

const AddSlide = z
  .object({
    op: z.literal("add_slide"),
    slide: SlideSchema.describe("A DeckSpec slide"),
    position: z.number().int().min(1).optional().describe("1-based position of the new slide; default last"),
    layout: z.string().min(1).max(200).optional().describe("Layout name from the outline; default: matched to the slide kind"),
  })
  .strict();

const DeleteSlide = z.object({ op: z.literal("delete_slide"), slide: SlideRef }).strict();

const MoveSlide = z.object({ op: z.literal("move_slide"), slide: SlideRef, to: z.number().int().min(1) }).strict();

const UpdateChart = z
  .object({
    op: z.literal("update_chart"),
    slide: SlideRef,
    chart: z.union([z.number().int().min(1), z.string().min(1).max(200)]).default(1).describe("1-based chart on the slide, or its title"),
    categories: DeckChartSchema.shape.categories,
    series: DeckChartSchema.shape.series,
  })
  .strict();

const SetNotes = z
  .object({
    op: z.literal("set_notes"),
    slide: SlideRef,
    text: z.string().max(10_000).describe("Speaker notes, replacing the slide's; one paragraph per line"),
  })
  .strict();

const SetTableCell = z
  .object({
    op: z.literal("set_table_cell"),
    slide: SlideRef,
    table: z.number().int().min(1).default(1).describe("1-based table on the slide"),
    row: z.union([z.number().int().min(1), z.string().min(1).max(500)]).describe("1-based row (1 = header row) or the text of the row's first cell"),
    column: z.union([z.number().int().min(1), z.string().min(1).max(500)]).describe("1-based column or the header text of the column"),
    text: z.string().max(2000).describe("New cell text; keeps the cell's formatting"),
  })
  .strict();

export const DeckEditOpSchema = z.discriminatedUnion("op", [DeckReplaceText, SetShapeText, FitTextBox, AddSlide, DeleteSlide, MoveSlide, UpdateChart, SetNotes, SetTableCell]);
export type DeckEditOp = z.output<typeof DeckEditOpSchema>;

export const DeckEditPlanSchema = z.object({ ops: z.array(DeckEditOpSchema).min(1).max(500) }).strict();
export type DeckEditPlan = z.output<typeof DeckEditPlanSchema>;
export type DeckEditPlanInput = z.input<typeof DeckEditPlanSchema>;

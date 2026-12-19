// Input schemas and descriptions of the eleven tools, shared by every host
// (eve, MCP, AI SDK). A host words where files live (a sandbox path, a local
// path) through ToolWording; the rest of the text is the same everywhere.

import { DeckEditPlanSchema, DocumentEditPlanSchema, WorkbookEditPlanSchema } from "@vatsonai/office-edit";
import { DeckSpecSchema, DocumentSpecSchema, LocaleSchema, WorkbookSpecSchema } from "@vatsonai/office-spec";
import { z } from "zod";

import { editInput } from "./edit";

const templateArg = (kind: string, what: string) =>
  z
    .string()
    .max(1024)
    .optional()
    .describe(`Path of a .${kind} to copy the look of (${what}). Its writing style is checked too; call extract_style first`);

export const createWorkbookInput = z.object({
  filename: z.string().max(120).optional().describe("File name without folders, e.g. 'Cash plan 2027'. The .xlsx extension is added."),
  template: templateArg("xlsx", "theme, default font, header style, cell and table styles"),
  spec: WorkbookSpecSchema.extend({
    locale: LocaleSchema.optional().describe("BCP 47 tag for number and date formats; default from the host settings"),
  }),
});

export const createDeckInput = z.object({
  filename: z.string().max(120).optional().describe("File name without folders, e.g. 'Q3 review'. The .pptx extension is added."),
  template: templateArg("pptx", "theme, master, layouts and slide size"),
  spec: DeckSpecSchema.extend({
    lang: LocaleSchema.optional().describe("BCP 47 language tag of the slide text; default from the host settings"),
  }),
});

export const createDocumentInput = z.object({
  filename: z.string().max(120).optional().describe("File name without folders, e.g. 'Supplier review'. The .docx extension is added."),
  template: templateArg("docx", "styles, numbering, page setup, header and footer"),
  spec: DocumentSpecSchema.extend({
    lang: LocaleSchema.optional().describe("BCP 47 language tag of the text, for spelling and hyphenation; default from the host settings"),
  }),
});

const Cell = z.union([z.string().max(32_767), z.number(), z.boolean(), z.null()]);

export const writeCsvInput = z.object({
  filename: z.string().max(120).optional().describe("File name without folders, e.g. 'Open invoices'. The .csv extension is added."),
  header: z
    .array(z.string().max(1000))
    .max(500)
    .optional()
    .describe("Column names, written as the first row exactly as given. When the person named the columns, copy their names character for character: same case (lower case stays lower case), accents, spelling and order"),
  rows: z
    .array(z.array(Cell).max(500))
    .max(100_000)
    .describe("Data rows; each row is a list of cells. A number loses trailing zeros (1200.50 becomes 1200.5): send an amount whose decimals must stay as a string, or set decimals"),
  delimiter: z.enum([",", ";", "\t"]).optional().describe("Default ','. Use ';' when the reader's locale writes decimals with a comma"),
  bom: z.boolean().optional().describe("Start with a UTF-8 byte order mark so Excel reads accents correctly. Default: only when the text has non-ASCII characters"),
  locale: z.string().min(2).max(35).optional().describe("BCP 47 tag; when set, numbers use that locale's decimal separator"),
  decimals: z
    .union([z.literal("column"), z.array(z.number().int().min(0).max(10).nullable()).max(500)])
    .optional()
    .describe("Decimals of number cells: one count per column (null leaves a column as is), e.g. [null, 2] writes 1200.5 as 1200.50; or 'column' for each column's most decimals"),
});

export const readKindInput = z.enum(["docx", "xlsx", "pptx", "csv"]).optional().describe("A hint; the file's bytes decide when they clearly say otherwise");

/** read_text options shared by every wrapper. */
export const readFormulasInput = z
  .boolean()
  .optional()
  .describe("Workbooks: each value with its cell reference and each formula next to its result (B6: =SUM(B2:B5) -> 1,200), total rows marked. Use it before you plan an edit_workbook call. Default false");
export const readChangesInput = z
  .enum(["marked", "accepted"])
  .optional()
  .describe("Word tracked changes: marked shows inserted text as {+...+} and deleted text as [-...-] (default); accepted reads the text as if every change were accepted");

const pathArg = (what: string) => z.string().min(1).max(1024).describe(what);

export const readTextInput = z.object({
  path: pathArg("Path of the file, e.g. the path of a file the person attached"),
  kind: readKindInput,
  formulas: readFormulasInput,
  changes: readChangesInput,
});

export const previewFileInput = z.object({
  path: pathArg("Path of the .pptx, .xlsx or .docx, as a create tool returned it"),
  pages: z.string().max(40).optional().describe("Slides or pages to return images of, e.g. '1-3' or '2,5'. Default: the first six"),
  images: z.boolean().optional().describe("Also return PNG images of the slides or pages, for a model that reads images. Default false"),
});

export const extractStyleInput = z.object({
  path: pathArg("Path of a .docx, .pptx or .xlsx whose style to copy, e.g. a file the person attached"),
});

export const exportPdfInput = z.object({
  path: pathArg("Path of the .pptx, .xlsx or .docx"),
  pages: z.string().max(80).optional().describe("Pages or slides to export, e.g. '1-3,5'. Default: all"),
  pdfA: z.boolean().optional().describe("PDF/A-2b for archiving. Default false"),
});

export const editWorkbookInput = editInput(WorkbookEditPlanSchema, "xlsx");
export const editDocumentInput = editInput(DocumentEditPlanSchema, "docx");
export const editDeckInput = editInput(DeckEditPlanSchema, "pptx");

export type CreateWorkbookInput = z.input<typeof createWorkbookInput>;
export type CreateDeckInput = z.input<typeof createDeckInput>;
export type CreateDocumentInput = z.input<typeof createDocumentInput>;
export type WriteCsvInput = z.input<typeof writeCsvInput>;
export type ReadTextInput = z.input<typeof readTextInput>;
export type PreviewFileInput = z.input<typeof previewFileInput>;
export type ExtractStyleInput = z.input<typeof extractStyleInput>;
export type ExportPdfInput = z.input<typeof exportPdfInput>;

export const TOOL_NAMES = [
  "create_workbook",
  "create_deck",
  "create_document",
  "write_csv",
  "read_text",
  "preview_file",
  "extract_style",
  "export_pdf",
  "edit_workbook",
  "edit_document",
  "edit_deck",
] as const;
export type ToolName = (typeof TOOL_NAMES)[number];

/** How a host words where files are. */
export interface ToolWording {
  /** What a create tool returns about the saved file, e.g. "the path of the saved file". */
  saved: string;
  /** What a model may give as an image source, e.g. "file path". */
  path: string;
  /** Where export_pdf puts the PDF, e.g. "a PDF next to the made files". */
  pdf: string;
}

export const EVE_WORDING: ToolWording = { saved: "the sandbox path of the file", path: "sandbox path", pdf: "office/<name>.pdf" };
export const GENERIC_WORDING: ToolWording = { saved: "the path of the saved file", path: "file path", pdf: "a PDF saved next to the made files" };

const DESCRIPTIONS: Record<ToolName, (w: ToolWording) => string> = {
  create_workbook: (w) => `Create an Excel workbook (.xlsx) from a WorkbookSpec: sheets with cells, live formulas, tables, named ranges, number formats, conditional formats, validation and native charts. Returns ${w.saved}, the computed values to check, and findings to fix (spec issues, formula errors). Load the office-files skill before the first call. Never build a Excel file with bash, zip or code: call this tool; do not answer with the text in the chat when a file was asked for. Put only facts the person gave in the file: no years, periods, names, reasons, judgements or chart values they did not give. Missing figures, names or dates: ask once, or mark each: a label such as [[Cost line 1]] and an empty input cell, never a typed guess; never invent plausible data. The result gives today's date; fix its findings before you deliver the file.`,
  create_deck: (w) => `Create a PowerPoint deck (.pptx) from a DeckSpec: slide kinds such as title, agenda, bullets, two columns, image, chart, table, comparison, KPIs, stat, timeline, cards (risks, next steps, a summary), decision, quote and closing, with a theme. Image src may be a ${w.path}. Returns ${w.saved} and findings to fix (spec issues, text that does not fit). Load the office-files skill before the first call. Never build a PowerPoint file with bash, zip or code: call this tool; do not answer with the text in the chat when a file was asked for. Put only facts the person gave in the file: no years, periods, names, reasons, judgements or chart values they did not give. Missing figures, names or dates: ask once, or write each as a marked placeholder such as [[Revenue, EUR]]; never invent plausible data. The result gives today's date; fix its findings before you deliver the file.`,
  create_document: (w) => `Create a Word document (.docx) from a DocumentSpec: title, headings (three levels, real heading styles), paragraphs, bullet, numbered and clause (1.1.1) lists, definitions, tables, images with numbered captions, a table of contents, footnotes and endnotes, comments with replies, tracked changes, sections (landscape pages, own header and footer), page breaks. Image src: a data: URI or a ${w.path} (PNG, JPEG, SVG). Returns ${w.saved} and findings to fix. Load the office-files skill before the first call. Never build a Word file with bash, zip or code: call this tool; do not answer with the text in the chat when a file was asked for. Put only facts the person gave in the file: no years, periods, names, reasons, judgements or sections they did not give. Missing figures, names or dates: ask once, or write each as a marked placeholder such as [[Revenue, EUR]]; never invent plausible data. The result gives today's date; fix its findings before you deliver the file.`,
  write_csv: (w) => `Write rows to a CSV file (UTF-8, RFC 4180 quoting). Text that a spreadsheet would run as a formula is written as text. Returns ${w.saved}. Use create_workbook instead when the person needs formulas, formats or charts. Write only rows and values the person gave. Column names the person gave go into header verbatim (same case and spelling; never capitalise them). No data given: ask once, or write the header and one row of marked placeholders such as [[Invoice number]]; never invent rows. The result gives today's date.`,
  read_text: () => `Read the text of a .docx, .xlsx, .pptx or .csv file, such as a file the person attached. Sheets come back as rows of cells, decks slide by slide with speaker notes. Hidden sheets, rows, slides, text and comments are marked as hidden.`,
  preview_file: () => `Check the layout of a .pptx, .xlsx or .docx you created before you give it to the person: text that does not fit its box, cut-off cells, empty or off-centre slides, empty charts, formula errors, a lonely last page. Returns an outline of each slide, sheet or page and findings with a fix for each. Set images: true to also see PNGs of the pages (vision models only).`,
  extract_style: () => `Read the style of an example .docx, .pptx or .xlsx: fonts, colours, headings, page or slide layouts, and how its text is written. Returns rules to follow. Then pass the same file as \`template\` to the create tool of that kind.`,
  export_pdf: (w) => `Export a .pptx, .xlsx or .docx to ${w.pdf}. Needs LibreOffice for documents and workbooks; decks are drawn as images without it.`,
  edit_workbook: () => `Change an existing .xlsx in place of rebuilding it: set cells by ref or by column header and row label, fill a block of cells (set_range), insert or delete rows (formulas, ranges, tables and charts follow; a row added under the last line joins the total), add a sheet from a WorkbookSpec sheet, rename or delete a sheet, set column widths, point a chart at other data (update_chart: series by column header or range, categories, title). Formulas are recalculated. Everything you do not touch stays as it was. On a missing anchor it lists the closest matches and the sheet outline. Only for a file the person gave you (a file a create tool made is changed by calling that tool again with the fixed spec). Read the file with read_text or dryRun first, and anchor on text you saw there.`,
  edit_document: () => `Change an existing .docx without rebuilding it: replace text keeping its formatting, fill {{placeholders}}, insert DocumentSpec blocks before or after a heading or paragraph (a list next to a list continues its numbering), rewrite or delete a paragraph or section, add a table row, leave a comment. Set track to record text edits as tracked changes, marked word by word. Everything you do not touch stays as it was. On a missing anchor it lists the closest headings. For a file the person gave you, read the file with read_text or dryRun first and anchor on text you saw there. The remove_page_break op also works on a generated document when preview_file identifies a standalone manual break. Confirm the candidate from rendered pages, leave out track, save a copy and preview it again. For other fixes to a generated document, correct the spec and call the create tool again.`,
  edit_deck: () => `Change an existing .pptx without rebuilding it: replace text, set the text of a placeholder or shape keeping its formatting, add a slide from a DeckSpec slide in the deck's own look, delete or move slides, update a chart's categories and series, set a table cell, set speaker notes. Everything you do not touch stays as it was. On a missing anchor it lists the slides and shapes. For a file the person gave you, read it with read_text or dryRun first and anchor on text you saw there. The fit_text_box op also works on a generated deck when preview_file identifies a partially off-slide text box. Confirm the clipping in the slide image, save a copy and preview it again. For other fixes to a generated deck, correct the spec and call the create tool again.`,
};

/** The description the model sees for a tool, worded for a host (default: local files). */
export function toolDescription(name: ToolName, wording: ToolWording = GENERIC_WORDING): string {
  return DESCRIPTIONS[name](wording);
}

import { z } from "zod";
import { HexColorSchema, LocaleSchema, SpecIdSchema } from "./common";

// WorkbookSpec: what the model emits for an .xlsx deliverable. Plain JSON, sparse
// cells addressed by A1 refs, dense blocks as tables. Formulas stay live: the
// compiler writes them, a forced recalc (@vatsonai/office-render) fills cached values.

const A1_CELL = /^\$?[A-Za-z]{1,3}\$?[1-9][0-9]{0,6}$/;
const A1_RANGE = /^\$?[A-Za-z]{1,3}\$?[1-9][0-9]{0,6}(:\$?[A-Za-z]{1,3}\$?[1-9][0-9]{0,6})?$/;

export const CellRefSchema = z
  .string()
  .regex(A1_CELL, "Cell ref must be A1 style, e.g. B3")
  .describe("A1 cell reference on the same sheet, e.g. B3");

export const RangeRefSchema = z
  .string()
  .regex(A1_RANGE, "Range must be A1 style, e.g. B2:B13")
  .describe("A1 range on the same sheet, e.g. B2:B13");

/** Range that may name a sheet: `'Sales 2026'!$D$2:$D$13`. Checked semantically. */
export const QualifiedRangeSchema = z
  .string()
  .min(2)
  .describe("Range, optionally sheet-qualified: 'Sheet name'!A2:A13");

/**
 * Excel number format code, e.g. `#,##0 "Ft"`, `0.0%`, `yyyy.mm.dd.`, or a
 * preset the compiler writes for the workbook locale: `currency` (the
 * locale's currency) or `currency:EUR`, `thousands` (12.3k), `millions`
 * (1.2M), `percent` or `percent:1`, `integer`, `decimal:2`, `date`.
 */
export const NumberFormatSchema = z
  .string()
  .min(1)
  .max(255)
  .describe(
    "Excel format code (#,##0, 0.0%, mmm yy) or a preset: currency:USD (2 decimals), currency:USD:0 (whole amounts, best for plans, budgets and P&L lines), thousands, millions, percent:1, integer, decimal:2, date",
  );

/**
 * What a cell is for. Drives the colour convention the design rules ask for
 * (inputs blue, formulas black, links to other sheets green) unless a style overrides.
 */
export const CellRoleSchema = z.enum(["input", "calc", "link", "header", "label", "total", "note"]);
export type CellRole = z.infer<typeof CellRoleSchema>;

export const BorderSchema = z.enum(["none", "thin", "medium", "bottom", "top", "topBottom", "doubleBottom"]);

export const CellStyleSchema = z
  .object({
    bold: z.boolean().optional(),
    italic: z.boolean().optional(),
    fontSize: z.number().min(6).max(48).optional(),
    fontColor: HexColorSchema.optional(),
    fill: HexColorSchema.optional(),
    numFmt: NumberFormatSchema.optional(),
    align: z.enum(["left", "center", "right"]).optional(),
    valign: z.enum(["top", "middle", "bottom"]).optional(),
    wrap: z.boolean().optional(),
    indent: z.number().int().min(0).max(10).optional(),
    border: BorderSchema.optional(),
  })
  .strict();
export type CellStyle = z.infer<typeof CellStyleSchema>;

export const NamedStyleSchema = CellStyleSchema.extend({
  id: SpecIdSchema,
}).strict();

export const CellValueSchema = z.union([z.string(), z.number(), z.boolean(), z.null()]);
export type CellValue = z.infer<typeof CellValueSchema>;

export const CellSchema = z
  .object({
    ref: CellRefSchema,
    value: CellValueSchema.optional().describe("Literal value. Numbers as numbers, never as formatted text."),
    formula: z
      .string()
      .min(1)
      .optional()
      .describe("Excel formula in English function names, with or without leading '='. Use for every derived number."),
    role: CellRoleSchema.optional(),
    style: z.union([SpecIdSchema, CellStyleSchema]).optional().describe("Named style id or inline style"),
    note: z.string().max(2000).optional().describe("Cell comment, e.g. the source of an assumption"),
    placeholder: z
      .boolean()
      .optional()
      .describe("The value is a stand-in the brief did not give: shown marked for the user to replace. In text, [[Name]] marks one too."),
  })
  .strict()
  .refine((c) => !(c.value !== undefined && c.value !== null && c.formula), {
    message: "A cell holds either a value or a formula, not both",
  });
export type CellSpec = z.infer<typeof CellSchema>;

/** A formula cell inside a table row: `{ "formula": "C2*Egysegar" }`. */
export const TableCellSchema = z.union([CellValueSchema, z.object({ formula: z.string().min(1) }).strict()]);

export const TableColumnSchema = z
  .object({
    header: z.string().min(1).max(255),
    numFmt: NumberFormatSchema.optional(),
    role: CellRoleSchema.optional(),
    width: z.number().min(1).max(255).optional(),
    total: z.enum(["sum", "average", "count", "min", "max", "none"]).optional(),
  })
  .strict();

export const TableSchema = z
  .object({
    id: SpecIdSchema.optional(),
    name: z
      .string()
      .regex(/^[A-Za-z_À-ɏ][A-Za-z0-9_.À-ɏ]*$/, "Table name: letters, digits, '_' and '.'")
      .max(255)
      .optional(),
    at: CellRefSchema.describe("Top-left cell of the header row"),
    columns: z.array(TableColumnSchema).min(1).max(100),
    rows: z.array(z.array(TableCellSchema)).max(1_000_000).describe("Data rows; [] when rowsFrom names a CSV file"),
    rowsFrom: z
      .string()
      .min(1)
      .max(1024)
      .optional()
      .describe("A CSV file the caller loads into rows (its header row is skipped), for large data; the engine never reads files"),
    banded: z.boolean().optional(),
    totalsRow: z.boolean().optional(),
  })
  .strict();
export type TableSpec = z.infer<typeof TableSchema>;

export const ConditionalFormatSchema = z
  .object({
    range: RangeRefSchema,
    rule: z.discriminatedUnion("type", [
      z
        .object({
          type: z.literal("cellIs"),
          operator: z.enum(["gt", "gte", "lt", "lte", "eq", "neq", "between"]),
          value: z.union([z.number(), z.string()]),
          value2: z.union([z.number(), z.string()]).optional(),
        })
        .strict(),
      z.object({ type: z.literal("formula"), formula: z.string().min(1) }).strict(),
      z
        .object({
          type: z.literal("colorScale"),
          minColor: HexColorSchema,
          midColor: HexColorSchema.optional(),
          maxColor: HexColorSchema,
        })
        .strict(),
      z.object({ type: z.literal("dataBar"), color: HexColorSchema }).strict(),
      z
        .object({
          type: z.literal("iconSet"),
          icons: z.enum(["3arrows", "3trafficLights", "3symbols", "3flags", "4arrows", "4rating", "5arrows", "5rating"]).default("3trafficLights"),
          reverse: z.boolean().optional(),
          showValue: z.boolean().optional().describe("Default true; false shows the icon only"),
        })
        .strict(),
      z
        .object({
          type: z.enum(["top", "bottom"]),
          rank: z.number().int().min(1).max(1000),
          percent: z.boolean().optional().describe("rank is a percentage of the cells"),
        })
        .strict(),
      z.object({ type: z.literal("aboveAverage"), below: z.boolean().optional() }).strict(),
      z.object({ type: z.literal("containsText"), text: z.string().min(1).max(255) }).strict(),
      z.object({ type: z.literal("duplicates"), unique: z.boolean().optional().describe("Highlight values that appear once instead") }).strict(),
    ]),
    style: CellStyleSchema.pick({ bold: true, fontColor: true, fill: true }).optional(),
  })
  .strict();

export const DataValidationSchema = z
  .object({
    range: RangeRefSchema,
    type: z.enum(["list", "whole", "decimal", "date", "textLength"]),
    values: z.array(z.string()).max(255).optional().describe("Allowed values for type=list"),
    source: QualifiedRangeSchema.optional().describe("Range or defined name holding the allowed values for type=list"),
    min: z.number().optional(),
    max: z.number().optional(),
    promptTitle: z.string().max(32).optional(),
    prompt: z.string().max(255).optional().describe("Input message shown when the cell is selected"),
    errorTitle: z.string().max(32).optional(),
    error: z.string().max(255).optional(),
    errorStyle: z.enum(["stop", "warning", "information"]).optional().describe("Default stop: a wrong value is refused"),
  })
  .strict();

export const ChartTypeSchema = z.enum(["column", "bar", "line", "area", "pie", "doughnut", "scatter", "waterfall"]);

const ChartAxisSchema = z
  .object({ title: z.string().max(255).optional(), numFmt: NumberFormatSchema.optional() })
  .strict();

export const WorkbookChartSchema = z
  .object({
    id: SpecIdSchema.optional(),
    type: ChartTypeSchema.describe("waterfall: one series of changes, drawn as stacked columns (Excel's own waterfall type is not written)"),
    stacked: z.union([z.boolean(), z.literal("percent")]).optional().describe("true stacks; \"percent\" stacks to 100%"),
    title: z.string().max(255).optional(),
    anchor: CellRefSchema.describe("Top-left cell the chart is placed at"),
    widthCols: z.number().int().min(2).max(40).optional().describe("Width in standard columns of 64 px, whatever the sheet's own widths are. Default 8"),
    heightRows: z.number().int().min(5).max(80).optional().describe("Height in standard rows of 20 px, whatever the sheet's own heights are. Default 15"),
    categories: QualifiedRangeSchema.optional().describe("Category labels range, e.g. 'Sales 2026'!A2:A13"),
    series: z
      .array(
        z
          .object({
            name: z.string().max(255).optional(),
            values: QualifiedRangeSchema,
            color: HexColorSchema.optional(),
            type: z.enum(["column", "line", "area"]).optional().describe("Combo chart: this series as columns, a line or an area"),
            secondaryAxis: z.boolean().optional().describe("Plot on a second value axis on the right (combo charts)"),
          })
          .strict(),
      )
      .min(1)
      .max(12),
    yAxis: ChartAxisSchema.optional(),
    y2Axis: ChartAxisSchema.optional().describe("The secondary value axis"),
    totalLast: z.boolean().optional().describe("waterfall: the last point is a total bar, not a change"),
    xAxis: z.object({ title: z.string().max(255).optional() }).strict().optional(),
    legend: z.enum(["bottom", "right", "top", "none"]).optional(),
    showValues: z.boolean().optional().describe("A value label on every point. Default: on for column, bar, line, pie and doughnut charts with at most 8 points. A pie or doughnut shows percent shares"),
  })
  .strict();
export type WorkbookChartSpec = z.infer<typeof WorkbookChartSchema>;

export const SparklineSchema = z
  .object({
    at: CellRefSchema.describe("Cell the sparkline is drawn in"),
    range: QualifiedRangeSchema.describe("One row or column of values, e.g. B2:M2"),
    type: z.enum(["line", "column", "winLoss"]).default("line"),
    color: HexColorSchema.optional(),
    markers: z.boolean().optional().describe("Line: a marker on every point"),
    highLow: z.boolean().optional().describe("Mark the highest and lowest point"),
  })
  .strict();

export const PrintSetupSchema = z
  .object({
    repeatRows: z.number().int().min(1).max(50).optional().describe("Top rows repeated on every printed page (the header)"),
    repeatCols: z.number().int().min(1).max(20).optional().describe("Left columns repeated on every printed page"),
    fitWidth: z.boolean().optional().describe("Fit all columns on one page width. Default: when they nearly fit"),
    landscape: z.boolean().optional(),
    paper: z.enum(["A4", "letter"]).optional().describe("Default from the locale"),
    gridlines: z.boolean().optional().describe("Print the gridlines"),
    centre: z.boolean().optional().describe("Centre the sheet horizontally on the page. Default true"),
  })
  .strict();

export const SheetSchema = z
  .object({
    id: SpecIdSchema.optional(),
    name: z
      .string()
      .min(1)
      .max(31, "Excel sheet names are at most 31 characters")
      .refine((n) => !/[\\/?*[\]:]/.test(n), "Sheet names cannot contain \\ / ? * [ ] :")
      .refine((n) => !(n.startsWith("'") || n.endsWith("'")), "Sheet names cannot start or end with '"),
    title: z
      .union([z.string().min(1).max(255), z.literal(false)])
      .optional()
      .describe("Title row written in A1 (the sheet moves down to make room). Default: the workbook title on the first sheet; false for none"),
    tabColor: HexColorSchema.optional(),
    columns: z
      .array(
        z
          .object({
            col: z.string().regex(/^[A-Za-z]{1,3}$/, "Column letter, e.g. C"),
            width: z.number().min(0).max(255).optional(),
            hidden: z.boolean().optional(),
          })
          .strict(),
      )
      .optional(),
    rows: z
      .array(
        z
          .object({
            row: z.number().int().min(1).max(1_048_576).describe("Row number, e.g. 5"),
            height: z.number().min(1).max(409).describe("Least height in points (a standard row is 15). A row grows past it when its text needs more"),
          })
          .strict(),
      )
      .max(5000)
      .optional()
      .describe("Row heights. Rows left out fit their text"),
    freeze: z
      .object({ rows: z.number().int().min(0).max(100), cols: z.number().int().min(0).max(50) })
      .strict()
      .optional(),
    cells: z.array(CellSchema).max(50_000).default([]),
    tables: z.array(TableSchema).max(20).optional(),
    merges: z.array(RangeRefSchema).max(500).optional(),
    conditionalFormats: z.array(ConditionalFormatSchema).max(100).optional(),
    validations: z.array(DataValidationSchema).max(100).optional(),
    charts: z.array(WorkbookChartSchema).max(20).optional(),
    gridlines: z.boolean().optional().describe("Cell gridlines on screen. Default: hidden on a sheet with a table or a row of headers, shown elsewhere"),
    landscape: z.boolean().optional(),
    notes: z
      .array(z.string().min(1).max(300))
      .max(6)
      .optional()
      .describe("Short lines under the sheet's tables (italic, grey): how to read it, sources, assumptions, what the placeholder colour means"),
    autofilter: RangeRefSchema.optional().describe("Filter buttons on the header row of this range (tables have their own)"),
    sparklines: z.array(SparklineSchema).max(1000).optional(),
    print: PrintSetupSchema.optional(),
  })
  .strict();
export type SheetSpec = z.infer<typeof SheetSchema>;

export const DefinedNameSchema = z
  .object({
    name: z
      .string()
      .regex(/^[A-Za-z_À-ɏ][A-Za-z0-9_.À-ɏ]*$/, "Defined names: letters, digits, '_' and '.'")
      .max(255),
    ref: QualifiedRangeSchema.describe("Sheet-qualified target, e.g. 'Assumptions'!$B$3"),
    comment: z.string().max(255).optional(),
  })
  .strict();

export const WorkbookSpecSchema = z
  .object({
    version: z.literal(1).default(1),
    locale: LocaleSchema.default("en-US"),
    title: z.string().max(255).optional().describe("Workbook title in sentence case"),
    accounting: z
      .boolean()
      .optional()
      .describe("Money and amount formats in the accounting style: (1,200) for negatives in English locales, a dash for zero, thousands separators. Default true; false keeps formats exactly as given"),
    font: z
      .object({ name: z.string().min(1).max(64), size: z.number().min(6).max(24).optional() })
      .strict()
      .optional()
      .describe("Workbook font; default Calibri 11"),
    styles: z.array(NamedStyleSchema).max(100).optional(),
    names: z.array(DefinedNameSchema).max(500).optional(),
    sheets: z.array(SheetSchema).min(1).max(50),
  })
  .strict();

/** The spec after parsing (defaults applied, colours normalised). */
export type WorkbookSpec = z.output<typeof WorkbookSpecSchema>;
/** What the model may send (defaults optional). */
export type WorkbookSpecInput = z.input<typeof WorkbookSpecSchema>;

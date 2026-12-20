import type { CellRole, CellStyle, WorkbookSpec } from "@vatsonai/office-spec";
import * as X from "wasm-xlsxwriter";

// Cell styling for the workbook compiler. A cell's look = its role's default
// (inputs blue on a pale yellow fill, formulas black, links to other sheets green, headers bold on a
// light fill) with the named or inline style laid over it.

const ROLE_DEFAULTS: Record<CellRole, CellStyle> = {
  input: { fontColor: "0000FF", fill: "FFF2CC" },
  calc: { fontColor: "000000" },
  link: { fontColor: "008000" },
  header: { bold: true, fill: "F2F2F2", border: "bottom" },
  label: {},
  total: { bold: true, border: "top" },
  note: { italic: true, fontColor: "595959" },
};

const ALIGN: Record<NonNullable<CellStyle["align"]>, X.FormatAlign> = {
  left: X.FormatAlign.Left,
  center: X.FormatAlign.Center,
  right: X.FormatAlign.Right,
};

const VALIGN: Record<NonNullable<CellStyle["valign"]>, X.FormatAlign> = {
  top: X.FormatAlign.Top,
  middle: X.FormatAlign.VerticalCenter,
  bottom: X.FormatAlign.Bottom,
};

export const rgb = (hex: string) => X.Color.rgb(Number.parseInt(hex, 16));

/** Merges role default, then the referenced style; later keys win. */
export function resolveStyle(
  role: CellRole | undefined,
  style: string | CellStyle | undefined,
  named: ReadonlyMap<string, CellStyle>,
): CellStyle {
  const base = role ? ROLE_DEFAULTS[role] : {};
  const own = typeof style === "string" ? named.get(style) ?? {} : style ?? {};
  return { ...base, ...own };
}

/**
 * Builds and caches wasm `Format`s by their resolved style. Every format carries the
 * workbook font: a format without a font name falls back to Calibri 11 in the engine.
 */
export class FormatCache {
  private readonly cache = new Map<string, X.Format>();
  /** Rewrites a number format before it is used (accounting style, one percent precision per sheet). */
  numFmt: (numFmt: string) => string = (f) => f;
  constructor(private readonly font: WorkbookSpec["font"]) {}

  get(given: CellStyle): X.Format {
    const style = given.numFmt ? { ...given, numFmt: this.numFmt(given.numFmt) } : given;
    const key = JSON.stringify(style, Object.keys(style).sort());
    let fmt = this.cache.get(key);
    if (!fmt) {
      fmt = this.build(style);
      this.cache.set(key, fmt);
    }
    return fmt;
  }

  private build(s: CellStyle): X.Format {
    let f = new X.Format();
    if (this.font) {
      f = f.setFontName(this.font.name);
      if (this.font.size) f = f.setFontSize(this.font.size);
    }
    if (s.fontSize) f = f.setFontSize(s.fontSize);
    if (s.bold) f = f.setBold();
    if (s.italic) f = f.setItalic();
    if (s.fontColor) f = f.setFontColor(rgb(s.fontColor));
    if (s.fill) f = f.setBackgroundColor(rgb(s.fill));
    if (s.numFmt) f = f.setNumFormat(s.numFmt);
    // The engine drops an indent without a horizontal alignment when the cell has a vertical one.
    const align = s.align ?? (s.indent ? "left" : undefined);
    if (align) f = f.setAlign(ALIGN[align]);
    if (s.valign) f = f.setAlign(VALIGN[s.valign]);
    if (s.wrap) f = f.setTextWrap();
    if (s.indent) f = f.setIndent(s.indent);
    switch (s.border) {
      case "thin":
        f = f.setBorder(X.FormatBorder.Thin);
        break;
      case "medium":
        f = f.setBorder(X.FormatBorder.Medium);
        break;
      case "bottom":
        f = f.setBorderBottom(X.FormatBorder.Thin);
        break;
      case "top":
        f = f.setBorderTop(X.FormatBorder.Thin);
        break;
      case "topBottom":
        f = f.setBorderTop(X.FormatBorder.Thin).setBorderBottom(X.FormatBorder.Thin);
        break;
      case "doubleBottom":
        f = f.setBorderTop(X.FormatBorder.Thin).setBorderBottom(X.FormatBorder.Double);
        break;
      default:
        break;
    }
    return f;
  }
}

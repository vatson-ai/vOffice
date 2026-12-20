import type { SheetSpec, WorkbookSpec } from "@vatsonai/office-spec";
import { indexToColumn, PALETTE, parseQualifiedRange, quoteSheetName } from "@vatsonai/office-spec";
import JSZip from "jszip";
import { stampLang } from "../pptx/post-pass";
import { replaceBetween } from "../pptx/xml-spans";

// Zip post-pass over the engine's package for features the wasm binding does
// not expose: sheet tab colours, conditional formatting (with
// its dxf styles), data validation and top-down bar charts, and numbers in a
// form Excel reads. Plain string edits on known output.

type ConditionalFormat = NonNullable<SheetSpec["conditionalFormats"]>[number];
type DataValidation = NonNullable<SheetSpec["validations"]>[number];
type Sparkline = NonNullable<SheetSpec["sparklines"]>[number];

export const escapeXml = (s: string) =>
  s.replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;").replaceAll('"', "&quot;");

const argb = (hex: string) => `FF${hex}`;

/** Worksheet part path per sheet name, from workbook.xml and its rels. */
export async function sheetParts(zip: JSZip): Promise<Map<string, string>> {
  const wb = (await zip.file("xl/workbook.xml")?.async("string")) ?? "";
  const rels = (await zip.file("xl/_rels/workbook.xml.rels")?.async("string")) ?? "";
  const targets = new Map<string, string>();
  for (const m of rels.matchAll(/<(?:\w+:)?Relationship\b([^>]*)\/?>/g)) {
    const id = /\bId="([^"]*)"/.exec(m[1])?.[1];
    const target = /\bTarget="([^"]*)"/.exec(m[1])?.[1];
    if (id && target) targets.set(id, target.startsWith("/") ? target.slice(1) : `xl/${target}`);
  }
  const parts = new Map<string, string>();
  for (const m of wb.matchAll(/<(?:\w+:)?sheet\b([^>]*)\/?>/g)) {
    const name = /\bname="([^"]*)"/.exec(m[1])?.[1];
    const rid = /\b(?:r|\w+):id="([^"]*)"/.exec(m[1])?.[1];
    const part = rid ? targets.get(rid) : undefined;
    if (name && part) parts.set(decodeXml(name), part);
  }
  return parts;
}

export function decodeXml(s: string): string {
  return s
    .replaceAll("&lt;", "<")
    .replaceAll("&gt;", ">")
    .replaceAll("&quot;", '"')
    .replaceAll("&apos;", "'")
    .replaceAll("&amp;", "&");
}

/** Elements that follow conditionalFormatting/dataValidations in CT_Worksheet order. */
const AFTER_VALIDATIONS = [
  "hyperlinks",
  "printOptions",
  "pageMargins",
  "pageSetup",
  "headerFooter",
  "rowBreaks",
  "colBreaks",
  "customProperties",
  "cellWatches",
  "ignoredErrors",
  "smartTags",
  "drawing",
  "legacyDrawing",
  "legacyDrawingHF",
  "picture",
  "oleObjects",
  "controls",
  "webPublishItems",
  "tableParts",
  "extLst",
];

function insertBeforeFirst(xml: string, tags: readonly string[], fragment: string): string {
  let at = -1;
  for (const tag of tags) {
    const i = xml.search(new RegExp(`<${tag}[\\s>/]`));
    if (i !== -1 && (at === -1 || i < at)) at = i;
  }
  if (at === -1) at = xml.lastIndexOf("</worksheet>");
  return xml.slice(0, at) + fragment + xml.slice(at);
}

function setTabColor(xml: string, hex: string): string {
  const tab = `<tabColor rgb="${argb(hex)}"/>`;
  if (/<sheetPr\b[^>]*\/>/.test(xml)) return xml.replace(/<sheetPr\b([^>]*)\/>/, `<sheetPr$1>${tab}</sheetPr>`);
  if (/<sheetPr\b[^>]*>/.test(xml)) return xml.replace(/<sheetPr\b([^>]*)>/, `<sheetPr$1>${tab}`);
  return xml.replace(/(<worksheet\b[^>]*>)/, `$1<sheetPr>${tab}</sheetPr>`);
}

const CF_OPERATOR: Record<string, string> = {
  gt: "greaterThan",
  gte: "greaterThanOrEqual",
  lt: "lessThan",
  lte: "lessThanOrEqual",
  eq: "equal",
  neq: "notEqual",
  between: "between",
};

/** A cellIs operand: numbers as is, `=expr` as an expression, other text as a string literal. */
function operand(v: number | string): string {
  if (typeof v === "number") return String(v);
  if (v.startsWith("=")) return escapeXml(v.slice(1));
  if (/^-?\d+(\.\d+)?$/.test(v)) return v;
  return escapeXml(`"${v.replaceAll('"', '""')}"`);
}

/** Excel's "green fill with dark green text", the default for good-news rules (top, above average). */
const GOOD = { fontColor: "006100", fill: "C6EFCE" } as const;

function dxf(style: ConditionalFormat["style"], fallback?: ConditionalFormat["style"]): string {
  // Excel's default "light red fill with dark red text" when the spec gives no style.
  const s = style ?? fallback ?? { fontColor: "9C0006", fill: "FFC7CE" };
  const font = s.bold || s.fontColor ? `<font>${s.bold ? "<b/>" : ""}${s.fontColor ? `<color rgb="${argb(s.fontColor)}"/>` : ""}</font>` : "";
  const fill = s.fill ? `<fill><patternFill patternType="solid"><bgColor rgb="${argb(s.fill)}"/></patternFill></fill>` : "";
  return `<dxf>${font}${fill}</dxf>`;
}

const ICON_SETS: Record<string, [string, number]> = {
  "3arrows": ["3Arrows", 3],
  "3trafficLights": ["3TrafficLights1", 3],
  "3symbols": ["3Symbols", 3],
  "3flags": ["3Flags", 3],
  "4arrows": ["4Arrows", 4],
  "4rating": ["4Rating", 4],
  "5arrows": ["5Arrows", 5],
  "5rating": ["5Rating", 5],
};

/** Top-left cell of an sqref, for rules whose formula is relative to it. */
const topLeft = (range: string) => range.replaceAll("$", "").split(/[:\s]/)[0]!;

function conditionalFormatting(cfs: readonly ConditionalFormat[], addDxf: (xml: string) => number, priority: { n: number }): string {
  return cfs
    .map((cf) => {
      const r = cf.rule;
      const p = ++priority.n;
      let rule: string;
      switch (r.type) {
        case "cellIs": {
          const id = addDxf(dxf(cf.style));
          const formulas = `<formula>${operand(r.value)}</formula>${r.operator === "between" && r.value2 !== undefined ? `<formula>${operand(r.value2)}</formula>` : ""}`;
          rule = `<cfRule type="cellIs" dxfId="${id}" priority="${p}" operator="${CF_OPERATOR[r.operator]}">${formulas}</cfRule>`;
          break;
        }
        case "formula": {
          const id = addDxf(dxf(cf.style));
          const f = r.formula.startsWith("=") ? r.formula.slice(1) : r.formula;
          rule = `<cfRule type="expression" dxfId="${id}" priority="${p}"><formula>${escapeXml(f)}</formula></cfRule>`;
          break;
        }
        case "colorScale": {
          const mid = r.midColor ? '<cfvo type="percentile" val="50"/>' : "";
          const colors = [r.minColor, r.midColor, r.maxColor].filter(Boolean).map((c) => `<color rgb="${argb(c!)}"/>`).join("");
          rule = `<cfRule type="colorScale" priority="${p}"><colorScale><cfvo type="min"/>${mid}<cfvo type="max"/>${colors}</colorScale></cfRule>`;
          break;
        }
        case "dataBar":
          rule = `<cfRule type="dataBar" priority="${p}"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="${argb(r.color)}"/></dataBar></cfRule>`;
          break;
        case "iconSet": {
          const [name, count] = ICON_SETS[r.icons] ?? ICON_SETS["3trafficLights"]!;
          const cfvo = Array.from({ length: count }, (_, i) => `<cfvo type="percent" val="${Math.round((i * 100) / count)}"/>`).join("");
          const attrs = `iconSet="${name}"${r.reverse ? ' reverse="1"' : ""}${r.showValue === false ? ' showValue="0"' : ""}`;
          rule = `<cfRule type="iconSet" priority="${p}"><iconSet ${attrs}>${cfvo}</iconSet></cfRule>`;
          break;
        }
        case "top":
        case "bottom": {
          const id = addDxf(dxf(cf.style, r.type === "top" ? GOOD : undefined));
          rule = `<cfRule type="top10" dxfId="${id}" priority="${p}" rank="${r.rank}"${r.percent ? ' percent="1"' : ""}${r.type === "bottom" ? ' bottom="1"' : ""}/>`;
          break;
        }
        case "aboveAverage": {
          const id = addDxf(dxf(cf.style, r.below ? undefined : GOOD));
          rule = `<cfRule type="aboveAverage" dxfId="${id}" priority="${p}"${r.below ? ' aboveAverage="0"' : ""}/>`;
          break;
        }
        case "containsText": {
          const id = addDxf(dxf(cf.style));
          const text = r.text.replaceAll('"', '""');
          rule = `<cfRule type="containsText" dxfId="${id}" priority="${p}" operator="containsText" text="${escapeXml(r.text)}"><formula>${escapeXml(`NOT(ISERROR(SEARCH("${text}",${topLeft(cf.range)})))`)}</formula></cfRule>`;
          break;
        }
        case "duplicates": {
          const id = addDxf(dxf(cf.style));
          rule = `<cfRule type="${r.unique ? "uniqueValues" : "duplicateValues"}" dxfId="${id}" priority="${p}"/>`;
          break;
        }
      }
      return `<conditionalFormatting sqref="${cf.range.replaceAll("$", "")}">${rule}</conditionalFormatting>`;
    })
    .join("");
}

function listSource(ref: string, sheetName: string): string {
  const q = parseQualifiedRange(ref);
  if (!q) return ref;
  const abs = (row: number, col: number) => `$${indexToColumn(col)}$${row + 1}`;
  const range = `${abs(q.start.row, q.start.col)}:${abs(q.end.row, q.end.col)}`;
  return q.sheet && q.sheet !== sheetName ? `${quoteSheetName(q.sheet)}!${range}` : range;
}

function dataValidations(dvs: readonly DataValidation[], sheetName: string): string {
  const items = dvs.map((v) => {
    const attrs = [`type="${v.type}"`, 'allowBlank="1"', 'showInputMessage="1"', 'showErrorMessage="1"'];
    let formulas = "";
    if (v.type === "list") {
      const f = v.source ? listSource(v.source, sheetName) : `"${(v.values ?? []).join(",").replaceAll('"', '""')}"`;
      formulas = `<formula1>${escapeXml(f)}</formula1>`;
    } else if (v.min !== undefined && v.max !== undefined) {
      attrs.push('operator="between"');
      formulas = `<formula1>${v.min}</formula1><formula2>${v.max}</formula2>`;
    } else if (v.min !== undefined) {
      attrs.push('operator="greaterThanOrEqual"');
      formulas = `<formula1>${v.min}</formula1>`;
    } else if (v.max !== undefined) {
      attrs.push('operator="lessThanOrEqual"');
      formulas = `<formula1>${v.max}</formula1>`;
    } else {
      // A typed validation without bounds: any value of that type.
      attrs.push('operator="greaterThanOrEqual"');
      formulas = `<formula1>${v.type === "textLength" ? 0 : -1e307}</formula1>`;
    }
    if (v.promptTitle) attrs.push(`promptTitle="${escapeXml(v.promptTitle)}"`);
    if (v.prompt) attrs.push(`prompt="${escapeXml(v.prompt)}"`);
    if (v.errorStyle && v.errorStyle !== "stop") attrs.push(`errorStyle="${v.errorStyle}"`);
    if (v.errorTitle) attrs.push(`errorTitle="${escapeXml(v.errorTitle)}"`);
    if (v.error) attrs.push(`error="${escapeXml(v.error)}"`);
    attrs.push(`sqref="${v.range.replaceAll("$", "")}"`);
    return `<dataValidation ${attrs.join(" ")}>${formulas}</dataValidation>`;
  });
  return items.length ? `<dataValidations count="${items.length}">${items.join("")}</dataValidations>` : "";
}

function appendDxfs(styles: string, dxfs: readonly string[]): string {
  if (dxfs.length === 0) return styles;
  const existing = /<dxfs count="(\d+)"\s*\/>/.exec(styles);
  if (existing) {
    return styles.replace(existing[0], `<dxfs count="${dxfs.length}">${dxfs.join("")}</dxfs>`);
  }
  const open = /<dxfs count="(\d+)">/.exec(styles);
  if (open) {
    const count = Number(open[1]) + dxfs.length;
    return styles.replace(open[0], `<dxfs count="${count}">`).replace("</dxfs>", `${dxfs.join("")}</dxfs>`);
  }
  const at = styles.search(/<tableStyles[\s>/]|<colors[\s>]|<extLst[\s>]|<\/styleSheet>/);
  return `${styles.slice(0, at)}<dxfs count="${dxfs.length}">${dxfs.join("")}</dxfs>${styles.slice(at)}`;
}

function existingDxfCount(styles: string): number {
  return Number(/<dxfs count="(\d+)"/.exec(styles)?.[1] ?? 0);
}

/**
 * The engine writes table total-row formulas as `SUBTOTAL(109,[Col])`. Excel resolves the
 * bare `[Col]`, LibreOffice does not (#NAME? after recalc). Excel itself stores the
 * table-qualified form, so qualify them: `SUBTOTAL(109,Table[Col])`.
 */
async function qualifyTotalRows(zip: JSZip, part: string, xml: string): Promise<string> {
  const relsPath = part.replace(/([^/]+)$/, "_rels/$1.rels");
  const rels = (await zip.file(relsPath)?.async("string")) ?? "";
  let out = xml;
  for (const m of rels.matchAll(/<Relationship\b[^>]*Type="[^"]*\/table"[^>]*>/g)) {
    const target = /\bTarget="([^"]*)"/.exec(m[0])?.[1];
    if (!target) continue;
    const tablePath = target.startsWith("/") ? target.slice(1) : new URL(target, `file:///${part}`).pathname.slice(1);
    const table = (await zip.file(tablePath)?.async("string")) ?? "";
    const name = /\bdisplayName="([^"]*)"/.exec(table)?.[1];
    const ref = /<table\b[^>]*\bref="([A-Z]+)(\d+):([A-Z]+)(\d+)"/.exec(table);
    if (!(name && ref)) continue;
    out = qualifyThisRowRefs(out, name, Number(ref[2]), Number(ref[4]));
    if (!/\btotalsRowCount="1"/.test(table)) continue;
    const totalRow = ref[4];
    out = out.replace(new RegExp(`(<c r="[A-Z]+${totalRow}"[^>]*><f>)SUBTOTAL\\((\\d+),\\[`, "g"), `$1SUBTOTAL($2,${name}[`);
  }
  return out;
}

/**
 * `[@Col]` and `[@[Col name]]` are how Excel shows a this-row reference, not
 * how it stores one: the file format has `Table[[#This Row],[Col]]`, and a
 * file with the short form gives Err:507 in LibreOffice. Rewrites the short
 * form in the formulas of rows `firstRow`..`lastRow` (the table's range).
 */
function qualifyThisRowRefs(xml: string, table: string, firstRow: number, lastRow: number): string {
  if (!xml.includes("[@")) return xml;
  return xml.replace(/(<c r="[A-Z]+(\d+)"[^>]*><f\b[^>]*>)([^<]*)(<\/f>)/g, (m, open: string, row: string, formula: string, close: string) => {
    const r = Number(row);
    if (r < firstRow || r > lastRow || !formula.includes("[@")) return m;
    return `${open}${expandThisRow(formula, table)}${close}`;
  });
}

/** One formula's `[@x]`, `[@[x]]` and `T[@x]` written as `T[[#This Row],[x]]`; text in quotes is left alone. */
export function expandThisRow(formula: string, table: string): string {
  let out = "";
  let i = 0;
  let quoted = false;
  while (i < formula.length) {
    const ch = formula[i];
    if (ch === '"') {
      quoted = !quoted;
      out += ch;
      i++;
      continue;
    }
    if (quoted || ch !== "[" || formula[i + 1] !== "@") {
      out += ch;
      i++;
      continue;
    }
    // Column name: `[@[name]]` (`'` escapes the next character) or `[@name]`.
    let j = i + 2;
    let col = "";
    if (formula[j] === "[") {
      j++;
      while (j < formula.length && formula[j] !== "]") {
        if (formula[j] === "'" && j + 1 < formula.length) col += formula[j++];
        col += formula[j++];
      }
      if (formula[j + 1] !== "]") {
        out += ch;
        i++;
        continue;
      }
      j += 2;
    } else {
      while (j < formula.length && formula[j] !== "]" && formula[j] !== "[") col += formula[j++];
      if (formula[j] !== "]") {
        out += ch;
        i++;
        continue;
      }
      j++;
    }
    const prefixed = /[A-Za-z0-9_.\u00C0-\u024F]$/.test(out);
    out += `${prefixed ? "" : table}[[#This Row],[${col}]]`;
    i = j;
  }
  return out;
}

/**
 * Horizontal bar charts list categories bottom-up by default, the reverse of the
 * table they plot. Reverse the category axis and keep the value axis at the
 * bottom (it now crosses at the maximum category), so the chart reads top-down.
 */
export function topDownBarChart(xml: string): string {
  if (!/<c:barDir val="bar"\/>/.test(xml)) return xml;
  return xml
    .replace(/<c:catAx>[\s\S]*?<\/c:catAx>/g, (ax) => ax.replace('<c:orientation val="minMax"/>', '<c:orientation val="maxMin"/>'))
    .replace(/<c:valAx>[\s\S]*?<\/c:valAx>/g, (ax) => ax.replace('<c:crosses val="autoZero"/>', '<c:crosses val="max"/>'));
}

/**
 * Office and LibreOffice list the legend of a clustered horizontal bar chart
 * bottom-up, the order the bars stack on a bottom-up category axis. With the
 * axis turned top-down (`topDownBarChart`) that reads backwards: Budget and
 * Actual came out as "Actual, Budget". Writing the series in reverse order
 * (`<c:order>` renumbered, `<c:idx>` and so the colours kept) puts the legend
 * back in the spec's order; within each cluster the first spec series is then
 * the lower bar. Stacked bars, columns and single series are left alone.
 */
export function legendInSeriesOrder(xml: string): string {
  if (!/<c:barDir val="bar"\/>/.test(xml) || !/<c:grouping val="clustered"\/>/.test(xml)) return xml;
  return xml.replace(/<c:barChart>[\s\S]*?<\/c:barChart>/g, (chart) => {
    const series = chart.match(/<c:ser>[\s\S]*?<\/c:ser>/g) ?? [];
    if (series.length < 2) return chart;
    const first = series[0]!;
    const last = series[series.length - 1]!;
    const start = chart.indexOf(first);
    const end = chart.lastIndexOf(last) + last.length;
    const reversed = [...series].reverse().map((ser, k) => ser.replace(/<c:order val="\d+"\/>/, `<c:order val="${k}"/>`));
    return chart.slice(0, start) + reversed.join("") + chart.slice(end);
  });
}

/**
 * Bars, columns and areas are read by their length from the baseline, so their
 * value axis must start at 0. Without `<c:min>` Excel and LibreOffice start the
 * axis near the data when the values are close (375k and 420k drew from 350k).
 * Write `<c:min val="0"/>` when every number cache is complete and no value is
 * negative. A cache with missing points (formula cells before any recalc) could
 * hide a negative result, so such a chart keeps the auto scale. Line and scatter
 * charts keep their own rule (a line is read by its slope).
 */
export function zeroBaseValueAxis(xml: string): string {
  if (!/<c:(?:barChart|bar3DChart|areaChart|area3DChart)>/.test(xml)) return xml;
  if (/<c:(?:lineChart|scatterChart)>/.test(xml)) return xml;
  const caches = [...xml.matchAll(/<c:val>[\s\S]*?<c:numCache>([\s\S]*?)<\/c:numCache>/g)].map((m) => m[1]);
  if (caches.length === 0) return xml;
  for (const cache of caches) {
    const count = Number(/<c:ptCount val="(\d+)"\/>/.exec(cache)?.[1] ?? Number.NaN);
    const values = [...cache.matchAll(/<c:pt idx="\d+"[^>]*><c:v>([^<]*)<\/c:v><\/c:pt>/g)].map((m) => Number(m[1]));
    if (!(values.length === count && values.every((v) => Number.isFinite(v) && v >= 0))) return xml;
  }
  return xml.replace(/<c:valAx>[\s\S]*?<\/c:valAx>/g, (ax) =>
    /<c:min\b/.test(ax) ? ax : ax.replace(/<c:scaling>([\s\S]*?)<\/c:scaling>/, (_, inner: string) => `<c:scaling>${inner}<c:min val="0"/></c:scaling>`),
  );
}

/**
 * Bars under zero keep their sign and their fill. Without `<c:invertIfNegative>`
 * LibreOffice drew and labelled -40 as 40, and other programs may draw the bar
 * in white. The schema places it after the series fill.
 */
export function signedBars(xml: string): string {
  return replaceBetween(xml, "<c:barChart>", "</c:barChart>", (chart) =>
    replaceBetween(chart, "<c:ser>", "</c:ser>", (ser) =>
      ser.includes("<c:invertIfNegative ") ? ser : ser.replace(/<c:(?:pictureOptions|dPt|dLbls|trendline|errBars|cat|val)>/, (next) => `<c:invertIfNegative val="0"/>${next}`),
    ),
  );
}

/**
 * The engine writes every chart as `en-US` (`<c:lang>` and each run) with no font, so
 * chart text falls back to Calibri whatever the workbook font is. Stamp the spec
 * locale and give the chart space a default text font (inherited by title, axes,
 * legend and labels). CT_ChartSpace order: lang after date1904; txPr after
 * chart/spPr, before externalData/printSettings.
 */
export function localizeChart(xml: string, lang: string, fontName?: string): string {
  let out = stampLang(xml, lang);
  if (/<c:lang\b[^>]*\/>/.test(out)) out = out.replace(/<c:lang\b[^>]*\/>/, `<c:lang val="${lang}"/>`);
  else if (/<c:date1904\b[^>]*\/>/.test(out)) out = out.replace(/(<c:date1904\b[^>]*\/>)/, `$1<c:lang val="${lang}"/>`);
  else out = out.replace(/(<c:chartSpace\b[^>]*>)/, `$1<c:lang val="${lang}"/>`);
  if (!fontName) return out;
  const end = out.lastIndexOf("</c:chart>");
  if (end === -1) return out;
  const head = out.slice(0, end + "</c:chart>".length);
  let tail = out.slice(head.length);
  if (/^(?:<c:spPr>[\s\S]*?<\/c:spPr>)?<c:txPr>/.test(tail)) return out;
  const face = escapeXml(fontName);
  // Axis text, legend and labels: 9 pt in the muted grey; the title and value labels set their own size and colour.
  const txPr = `<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="900"><a:solidFill><a:srgbClr val="${PALETTE.muted}"/></a:solidFill><a:latin typeface="${face}"/><a:cs typeface="${face}"/></a:defRPr></a:pPr><a:endParaRPr lang="${lang}"/></a:p></c:txPr>`;
  const spPr = /^<c:spPr>[\s\S]*?<\/c:spPr>/.exec(tail)?.[0] ?? "";
  tail = spPr + txPr + tail.slice(spPr.length);
  return head + tail;
}

/** Hairline grid: 0.5 pt in a grey lighter than the table rule. */
const GRID = `<c:majorGridlines><c:spPr><a:ln w="6350"><a:solidFill><a:srgbClr val="E5E7EB"/></a:solidFill></a:ln></c:spPr></c:majorGridlines>`;
/** The category axis line: a 0.75 pt baseline in the table rule grey. */
const BASELINE = `<c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="${PALETTE.rule}"/></a:solidFill></a:ln></c:spPr>`;
const NO_LINE = "<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>";

/**
 * The default chart look. The engine writes bare axes, and Excel and
 * LibreOffice fill them in with their own defaults: minor tick marks on the
 * value axis, dark grid lines, a box round the chart and wide gaps between
 * bars. Here: no tick marks, a hairline grid, a light baseline under the
 * categories, no value axis line, no border or rounded corners round the chart,
 * and bars a little wider than the gaps. A chart whose every series carries a
 * value label drops its value axis and grid (they only repeat the figures),
 * unless the axis has a title.
 */
export function styleChart(xml: string): string {
  let out = xml;
  if (!/<c:roundedCorners\b/.test(out)) {
    out = /<c:lang\b[^>]*\/>/.test(out) ? out.replace(/(<c:lang\b[^>]*\/>)/, '$1<c:roundedCorners val="0"/>') : out.replace(/(<c:chartSpace\b[^>]*>)/, '$1<c:roundedCorners val="0"/>');
  }
  // Label flags the engine leaves out are written as off: LibreOffice reads a missing one as on
  // and drew the legend key, category and series name beside every value.
  out = out.replace(/<c:dLbls>[\s\S]*?<\/c:dLbls>/g, (lbls) => {
    const flags = ["showLegendKey", "showVal", "showCatName", "showSerName", "showPercent", "showBubbleSize"];
    if (flags.every((f) => lbls.includes(`<c:${f} `))) return lbls;
    const set = flags.map((f) => new RegExp(`<c:${f} val="([01]|true|false)"/>`).exec(lbls)?.[0] ?? `<c:${f} val="0"/>`).join("");
    const stripped = lbls.replace(new RegExp(`<c:(?:${flags.join("|")}) [^>]*/>`, "g"), "");
    return stripped.replace(/(<c:separator>|<c:showLeaderLines\b|<c:extLst>|<\/c:dLbls>)/, `${set}$1`);
  });
  const series = out.match(/<c:ser>[\s\S]*?<\/c:ser>/g) ?? [];
  const labelled = series.length > 0 && series.every((s) => /<c:dLbls>[\s\S]*?<c:showVal val="1"\/>/.test(s));
  const axis = (kind: "catAx" | "valAx" | "dateAx") => (ax: string) => {
    let a = ax.replace(/<c:(?:majorTickMark|minorTickMark)\b[^>]*\/>/g, "");
    a = a.replace(/(<c:tickLblPos\b[^>]*\/>)/, '<c:majorTickMark val="none"/><c:minorTickMark val="none"/>$1');
    const value = kind === "valAx" && !/<c:crossBetween val="midCat"\/>/.test(a);
    if (value && labelled && !/<c:title>/.test(a) && !/<c:delete val="1"\/>/.test(a)) {
      a = a.replace(/<c:delete\b[^>]*\/>/, "").replace(/(<\/c:scaling>)/, '$1<c:delete val="1"/>');
      a = a.replace(/<c:majorGridlines\/>|<c:majorGridlines>[\s\S]*?<\/c:majorGridlines>/, "");
    } else {
      a = a.replace(/<c:majorGridlines\/>|<c:majorGridlines>[\s\S]*?<\/c:majorGridlines>/, GRID);
    }
    if (!/<c:spPr>/.test(a)) a = a.replace(/(<c:tickLblPos\b[^>]*\/>)/, `$1${value ? NO_LINE : BASELINE}`);
    return a;
  };
  // Category labels at the edge of the plot, not on the zero line where bars under zero cover them.
  const low = (ax: string) => ax.replace(/<c:tickLblPos val="nextTo"\/>/, '<c:tickLblPos val="low"/>');
  out = out.replace(/<c:catAx>[\s\S]*?<\/c:catAx>/g, (ax) => low(ax));
  out = out.replace(/<c:dateAx>[\s\S]*?<\/c:dateAx>/g, (ax) => low(ax));
  // Straight lines between points: LibreOffice reads a missing <c:smooth> as smoothed.
  out = out.replace(/<c:lineChart>[\s\S]*?<\/c:lineChart>/g, (chart) =>
    chart.replace(/<c:ser>[\s\S]*?<\/c:ser>/g, (ser) => (/<c:smooth\b/.test(ser) ? ser : ser.replace(/(<c:extLst>[\s\S]*<\/c:ser>$|<\/c:ser>$)/, '<c:smooth val="0"/>$1'))),
  );
  out = out.replace(/<c:catAx>[\s\S]*?<\/c:catAx>/g, axis("catAx"));
  out = out.replace(/<c:dateAx>[\s\S]*?<\/c:dateAx>/g, axis("dateAx"));
  out = out.replace(/<c:valAx>[\s\S]*?<\/c:valAx>/g, axis("valAx"));
  // Bars about one and a half times as wide as the gaps between them.
  out = out.replace(/<c:barChart>[\s\S]*?<\/c:barChart>/g, (chart) =>
    /<c:gapWidth\b/.test(chart) ? chart : chart.replace(/(<c:overlap\b|<c:serLines>|<c:axId\b)/, '<c:gapWidth val="60"/>$1'),
  );
  // No border round the chart: it sits on the sheet like a figure in a report.
  const end = out.lastIndexOf("</c:chart>");
  if (end !== -1 && !out.slice(end).startsWith("</c:chart><c:spPr>")) {
    out = `${out.slice(0, end)}</c:chart><c:spPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr>${out.slice(end + "</c:chart>".length)}`;
  }
  return out;
}

const LITERAL = "VOLITERAL";

/**
 * Chart text as literal text. The writer reads some titles and series names
 * as a range: any with "!" ("a!B1" throws on an unknown sheet; "Plan!A1" links
 * the text to a cell), and others with quotes, brackets or "$" become a broken
 * <c:f> formula that Excel refuses. All chart text goes in as a hex
 * placeholder and `restoreChartText` puts the real text back.
 */
export function literalChartText(text: string): string {
  return `${LITERAL}${Buffer.from(text, "utf8").toString("hex")}`;
}

/** Long decimals in a chart's cached values (the writer prints 1e-300 with 300 zeros) in exponent form. */
export function exponentChartNumbers(xml: string): string {
  return xml.replace(/<c:numCache>[\s\S]*?<\/c:numCache>/g, (cache) =>
    cache.replace(/<c:v>(-?\d+(?:\.\d+)?)<\/c:v>/g, (whole, v: string) => (v.length <= 20 ? whole : `<c:v>${String(Number(v)).toUpperCase()}</c:v>`)),
  );
}

export function restoreChartText(xml: string): string {
  return xml.replace(new RegExp(`${LITERAL}([0-9a-f]+)`, "g"), (_, hex: string) => escapeXml(Buffer.from(hex, "hex").toString("utf8")));
}

/** True for a number the writer prints as a long run of digits (JavaScript switches to exponent form there). */
const longNumber = (v: unknown) => typeof v === "number" && v !== 0 && Number.isFinite(v) && /e/i.test(String(v));

/**
 * Numbers in exponent form. The writer prints 1e-300 as "0.000…0001" (302
 * characters) and 6.02e23 with every digit; Excel refuses a file with such a
 * value, though the schema and LibreOffice accept it. Only numeric cells
 * (no `t`, or `t="n"`) are touched: a formula's string result stays as it is.
 */
export function exponentNumbers(xml: string): string {
  return xml.replace(/(<c\b([^>]*)>(?:<f\b[^>]*\/>|<f\b[^>]*>[^<]*<\/f>)?<v>)(-?\d+(?:\.\d+)?)(<\/v>)/g, (whole, open: string, attrs: string, v: string, close: string) => {
    if (v.length <= 20 || /\st="(?!n")/.test(attrs)) return whole;
    return `${open}${String(Number(v)).toUpperCase()}${close}`;
  });
}

/**
 * Tabs and line breaks in table attribute values as character references. XML
 * reads a raw one in an attribute as a space, so a column name "a<tab>b" no
 * longer matches its header cell, and Excel refuses the file.
 */
export function tableAttributeWhitespace(xml: string): string {
  return xml.replace(/="([^"]*[\t\n\r][^"]*)"/g, (_, v: string) => `="${v.replaceAll("\t", "&#9;").replaceAll("\n", "&#10;").replaceAll("\r", "&#13;")}"`);
}

const SPARKLINE_EXT = "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}";
const X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
const XM = "http://schemas.microsoft.com/office/excel/2006/main";

/** Sparklines as the x14 worksheet extension Excel 2010+ and LibreOffice read; one group per sparkline. */
export function sparklineExt(sparklines: readonly Sparkline[], sheetName: string): string {
  if (!sparklines.length) return "";
  const groups = sparklines.map((sl) => {
    const q = parseQualifiedRange(sl.range);
    const range = q ? `${quoteSheetName(q.sheet ?? sheetName)}!${indexToColumn(q.start.col)}${q.start.row + 1}:${indexToColumn(q.end.col)}${q.end.row + 1}` : sl.range;
    const color = argb(sl.color ?? "1F4E79");
    const accent = argb("C0504D");
    const type = sl.type === "column" ? ' type="column"' : sl.type === "winLoss" ? ' type="stacked"' : "";
    const flags = `${sl.markers ? ' markers="1"' : ""}${sl.highLow ? ' high="1" low="1"' : ""}`;
    return (
      `<x14:sparklineGroup displayEmptyCellsAs="gap"${type}${flags}>` +
      `<x14:colorSeries rgb="${color}"/><x14:colorNegative rgb="${accent}"/><x14:colorAxis rgb="FF000000"/><x14:colorMarkers rgb="${color}"/>` +
      `<x14:colorFirst rgb="${color}"/><x14:colorLast rgb="${color}"/><x14:colorHigh rgb="${accent}"/><x14:colorLow rgb="${accent}"/>` +
      `<x14:sparklines><x14:sparkline><xm:f>${escapeXml(range)}</xm:f><xm:sqref>${sl.at.replaceAll("$", "").toUpperCase()}</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup>`
    );
  });
  return `<ext uri="${SPARKLINE_EXT}" xmlns:x14="${X14}"><x14:sparklineGroups xmlns:xm="${XM}">${groups.join("")}</x14:sparklineGroups></ext>`;
}

function addWorksheetExt(xml: string, ext: string): string {
  if (!ext) return xml;
  if (/<extLst>/.test(xml)) return xml.replace("</extLst>", `${ext}</extLst>`);
  return xml.replace("</worksheet>", `<extLst>${ext}</extLst></worksheet>`);
}

/**
 * A waterfall written as stacked columns (see waterfall.ts): its invisible base
 * series has no legend entry, and its helper values sit in hidden columns, so
 * the chart plots hidden cells.
 */
export function waterfallChart(xml: string): string {
  const first = /<c:ser>[\s\S]*?<\/c:ser>/.exec(xml)?.[0];
  if (!first || !/<c:grouping val="stacked"\/>/.test(xml) || !/<c:v>\u2063<\/c:v>|<c:v>&#x2063;<\/c:v>/.test(first)) return xml;
  let out = xml.replace(/<c:plotVisOnly val="1"\/>/, '<c:plotVisOnly val="0"/>');
  out = out.replace(/(<c:legend>\s*<c:legendPos [^>]*\/>)/, `$1<c:legendEntry><c:idx val="0"/><c:delete val="1"/></c:legendEntry>`);
  return out;
}

export async function postProcessWorkbook(bytes: Uint8Array, spec: WorkbookSpec): Promise<Uint8Array> {
  const spaced = spec.sheets.some((s) => s.tables?.some((t) => t.columns.some((c) => /[\t\n\r]/.test(c.header))));
  const long = spec.sheets.some((s) => s.cells.some((c) => longNumber(c.value)) || s.tables?.some((t) => t.rows.some((r) => r.some(longNumber))));
  const needs = long || spaced || spec.sheets.some(
    (s) =>
      s.tabColor ||
      s.conditionalFormats?.length ||
      s.validations?.length ||
      s.tables?.some((t) => t.totalsRow || t.rows.some((r) => r.some((c) => typeof c === "object" && c !== null && "formula" in c && c.formula.includes("[@")))) ||
      s.sparklines?.length ||
      s.charts?.length,
  );
  if (!needs) return bytes;

  const zip = await JSZip.loadAsync(bytes);
  const parts = await sheetParts(zip);
  const stylesPath = "xl/styles.xml";
  const styles = (await zip.file(stylesPath)?.async("string")) ?? "";
  const base = existingDxfCount(styles);
  const dxfs: string[] = [];
  const addDxf = (xml: string) => base + dxfs.push(xml) - 1;

  for (const sheet of spec.sheets) {
    const part = parts.get(sheet.name);
    const file = part ? zip.file(part) : null;
    if (!(part && file)) throw new Error(`Worksheet part for "${sheet.name}" not found`);
    let xml = await qualifyTotalRows(zip, part, await file.async("string"));
    if (long) xml = exponentNumbers(xml);
    if (sheet.tabColor) xml = setTabColor(xml, sheet.tabColor);
    const fragment =
      conditionalFormatting(sheet.conditionalFormats ?? [], addDxf, { n: 0 }) +
      dataValidations(sheet.validations ?? [], sheet.name);
    if (fragment) xml = insertBeforeFirst(xml, AFTER_VALIDATIONS, fragment);
    xml = addWorksheetExt(xml, sparklineExt(sheet.sparklines ?? [], sheet.name));
    zip.file(part, xml);
  }
  if (dxfs.length) zip.file(stylesPath, appendDxfs(styles, dxfs));
  if (spaced) {
    for (const path of Object.keys(zip.files).filter((p) => /^xl\/tables\/table\d+\.xml$/.test(p))) {
      zip.file(path, tableAttributeWhitespace(await zip.file(path)!.async("string")));
    }
  }
  for (const path of Object.keys(zip.files).filter((p) => /^xl\/charts\/chart\d+\.xml$/.test(p))) {
    const xml = await zip.file(path)!.async("string");
    const out = styleChart(localizeChart(signedBars(waterfallChart(zeroBaseValueAxis(legendInSeriesOrder(topDownBarChart(exponentChartNumbers(restoreChartText(xml))))))), spec.locale, spec.font?.name));
    if (out !== xml) zip.file(path, out);
  }

  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE", compressionOptions: { level: 6 } });
}

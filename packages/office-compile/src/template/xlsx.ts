import { openZip } from "@vatsonai/office-read";
import { PALETTE, type WorkbookSpec } from "@vatsonai/office-spec";
import { readXlsxStyles } from "@vatsonai/office-style";
import { replaceBetween } from "../pptx/xml-spans";
import type { TemplateNote } from "./docx";
import { Package } from "./package";
import { mainPart, setCoreProperties, setMainContentType } from "./shared";

// Excel template inheritance. Workbooks are built cell by cell from the spec,
// so the output stays our package and takes these parts of the template:
//
// - Theme: the template's theme part replaces ours (theme colours and the
//   heading/body fonts every theme-coloured cell and chart uses).
// - Default font: the template's first font (name, size, colour) becomes the
//   workbook font; `workbookFontFromTemplate` sets it on the spec before
//   compiling so every cell format carries it.
// - Header style: cells with the header role get the template's header row
//   font, fill and border (the first row of its first visible sheet with two
//   or more text cells).
// - Cell styles: the template's named cell styles are added, so they show in
//   Excel's cell style gallery.
// - Table style: our tables take the table style of the template's first
//   table (custom table styles are copied with their formats).
// - Charts: series colours become theme accents 1, 2, 3 ... in order.
//
// Not inherited: the template's sheets, cells, column widths, number formats,
// defined names, print setup and macros (none of them are copied).

const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/** The template's default font as a WorkbookSpec font, or null. */
export function workbookFontFromTemplate(template: Uint8Array): WorkbookSpec["font"] | null {
  const zip = openZip(template);
  const font = readXlsxStyles(zip.text("xl/styles.xml")).fonts[0];
  const name = font ? /<name val="([^"]+)"/.exec(font)?.[1] : undefined;
  if (!name) return null;
  const sz = Number(/<sz val="([\d.]+)"/.exec(font!)?.[1]);
  return { name, size: Number.isFinite(sz) && sz >= 6 && sz <= 24 ? sz : undefined };
}

const section = (xml: string, name: string) => new RegExp(`<${name}\\b[^>]*?(?:/>|>[\\s\\S]*?</${name}>)`).exec(xml)?.[0] ?? null;
const children = (block: string | null, name: string) => (block ? [...block.matchAll(new RegExp(`<${name}\\b[^>]*?(?:/>|>[\\s\\S]*?</${name}>)`, "g"))].map((m) => m[0]) : []);

/** Rewrites a section's children and its count attribute. */
function setSection(xml: string, name: string, items: readonly string[], before: string[]): string {
  const block = `<${name} count="${items.length}">${items.join("")}</${name}>`;
  const existing = section(xml, name);
  if (existing) return xml.replace(existing, () => block);
  for (const b of before) {
    const at = xml.indexOf(`<${b}`);
    if (at >= 0) return `${xml.slice(0, at)}${block}${xml.slice(at)}`;
  }
  return xml.replace("</styleSheet>", () => `${block}</styleSheet>`);
}

const ORDER = ["numFmts", "fonts", "fills", "borders", "cellStyleXfs", "cellXfs", "cellStyles", "dxfs", "tableStyles", "colors", "extLst"];
const after = (name: string) => ORDER.slice(ORDER.indexOf(name) + 1);

/** The template's header row cell format: raw font, fill and border XML. */
async function templateHeader(tpl: Package, styles: ReturnType<typeof readXlsxStyles>): Promise<{ font: string; fill: string; border: string } | null> {
  const wbPart = (await mainPart(tpl)) ?? "xl/workbook.xml";
  const wb = (await tpl.text(wbPart)) ?? "";
  const rels = await tpl.rels(wbPart);
  const sst = children(await tpl.text("xl/sharedStrings.xml"), "si");
  for (const sheet of children(section(wb, "sheets"), "sheet")) {
    if (/state="(hidden|veryHidden)"/.test(sheet)) continue;
    const rid = /r:id="([^"]+)"/.exec(sheet)?.[1];
    const part = rels.find((r) => r.id === rid)?.target;
    const xml = part ? await tpl.text(part) : null;
    if (!xml) continue;
    for (const row of children(section(xml, "sheetData"), "row")) {
      const cells = children(row, "c").filter((c) => /t="(s|inlineStr|str)"/.test(c) && (/t="s"/.test(c) ? !!sst[Number(/<v>(\d+)<\/v>/.exec(c)?.[1])] : true));
      if (cells.length < 2) continue;
      const s = Number(/\ss="(\d+)"/.exec(cells[0]!)?.[1] ?? 0);
      const xf = styles.cellXfs[s] ?? "";
      const id = (k: string) => Number(new RegExp(`${k}="(\\d+)"`).exec(xf)?.[1] ?? 0);
      return { font: styles.fonts[id("fontId")] ?? "", fill: styles.fills[id("fillId")] ?? "", border: styles.borders[id("borderId")] ?? "" };
    }
    return null;
  }
  return null;
}

export async function applyXlsxTemplate(ours: Uint8Array, template: Uint8Array, spec: WorkbookSpec): Promise<{ bytes: Uint8Array; notes: TemplateNote[] }> {
  const notes: TemplateNote[] = [];
  const tpl = await Package.load(template);
  const out = await Package.load(ours, false);
  const tplWb = (await mainPart(tpl)) ?? "xl/workbook.xml";
  if (!(await tpl.text(tplWb))?.includes("<sheets")) throw new Error("The template is not an Excel workbook");
  const tplRels = await tpl.rels(tplWb);

  // Theme.
  const tplTheme = tplRels.find((r) => r.type === `${REL}/theme`)?.target;
  const ourTheme = (await out.rels("xl/workbook.xml")).find((r) => r.type === `${REL}/theme`)?.target ?? "xl/theme/theme1.xml";
  const themeXml = tplTheme ? await tpl.text(tplTheme) : null;
  if (themeXml) out.set(ourTheme, themeXml);

  // Styles.
  const tplStylesXml = (await tpl.text(tplRels.find((r) => r.type === `${REL}/styles`)?.target ?? "xl/styles.xml")) ?? "";
  const tplStyles = readXlsxStyles(tplStylesXml);
  let xml = (await out.text("xl/styles.xml"))!;
  const fonts = children(section(xml, "fonts"), "font");
  const fills = children(section(xml, "fills"), "fill");
  const borders = children(section(xml, "borders"), "border");
  let cellXfs = children(section(xml, "cellXfs"), "xf");
  const styleXfs = children(section(xml, "cellStyleXfs"), "xf");
  const cellStyles = children(section(xml, "cellStyles"), "cellStyle");
  const numFmts = children(section(xml, "numFmts"), "numFmt");
  const dxfs = children(section(xml, "dxfs"), "dxf");

  // Default font: the template's, wholesale (theme colour and scheme included).
  if (tplStyles.fonts[0] && fonts.length) fonts[0] = tplStyles.fonts[0];

  // Header role cells: the pale F2F2F2 fill and the dark header band (the palette accent) are the
  // compiler's header fills and nothing else's.
  const header = await templateHeader(tpl, tplStyles);
  const bandFill = new RegExp(`<fgColor rgb="FF(F2F2F2|${PALETTE.accent})"\\/>`, "i");
  const headerFills = fills.flatMap((f, i) => (bandFill.test(f) ? [i] : []));
  if (header && headerFills.length) {
    const fontId = fonts.push(header.font || fonts[0]!) - 1;
    const fillId = header.fill && !/patternType="none"/.test(header.fill) ? fills.push(header.fill) - 1 : 0;
    const borderId = header.border ? borders.push(header.border) - 1 : 0;
    cellXfs = cellXfs.map((xf) =>
      headerFills.some((id) => new RegExp(`fillId="${id}"`).test(xf))
        ? xf
            .replace(/fontId="\d+"/, () => `fontId="${fontId}"`)
            .replace(/fillId="\d+"/, () => `fillId="${fillId}"`)
            .replace(/borderId="\d+"/, () => `borderId="${borderId}"`)
            .replace(/<xf\b/, (m) => (/applyBorder/.test(xf) ? m : `${m} applyBorder="1"`))
        : xf,
    );
  }

  // Named cell styles of the template (Normal stays ours).
  const nextFmt = () => Math.max(163, ...numFmts.map((n) => Number(/numFmtId="(\d+)"/.exec(n)?.[1]))) + 1;
  const added: string[] = [];
  for (const cs of children(section(tplStylesXml, "cellStyles"), "cellStyle")) {
    if (/builtinId="0"/.test(cs)) continue;
    const name = /name="([^"]+)"/.exec(cs)?.[1];
    if (!name || cellStyles.some((c) => c.includes(`name="${name}"`))) continue;
    const xf = children(section(tplStylesXml, "cellStyleXfs"), "xf")[Number(/xfId="(\d+)"/.exec(cs)?.[1] ?? -1)];
    if (!xf) continue;
    const get = (k: string) => Number(new RegExp(`${k}="(\\d+)"`).exec(xf)?.[1] ?? 0);
    let numFmtId = get("numFmtId");
    if (numFmtId >= 164) {
      const code = tplStyles.numFmts.get(numFmtId);
      const existing = numFmts.find((n) => code !== undefined && n.includes(`formatCode="${escapeAttr(code)}"`));
      if (existing) numFmtId = Number(/numFmtId="(\d+)"/.exec(existing)![1]);
      else if (code !== undefined) {
        const id = nextFmt();
        numFmts.push(`<numFmt numFmtId="${id}" formatCode="${escapeAttr(code)}"/>`);
        numFmtId = id;
      } else numFmtId = 0;
    }
    const fontId = fonts.push(tplStyles.fonts[get("fontId")] ?? fonts[0]!) - 1;
    const fillId = fills.push(tplStyles.fills[get("fillId")] ?? fills[0]!) - 1;
    const borderId = borders.push(tplStyles.borders[get("borderId")] ?? borders[0]!) - 1;
    const newXf = xf.replace(/numFmtId="\d+"/, () => `numFmtId="${numFmtId}"`).replace(/fontId="\d+"/, () => `fontId="${fontId}"`).replace(/fillId="\d+"/, () => `fillId="${fillId}"`).replace(/borderId="\d+"/, () => `borderId="${borderId}"`);
    const xfId = styleXfs.push(newXf) - 1;
    cellStyles.push(cs.replace(/xfId="\d+"/, () => `xfId="${xfId}"`));
    added.push(name);
  }

  // Table style: the template's first table's. A custom one comes with its formats.
  const tplTables = tpl.parts.filter((p) => /^xl\/tables\/table\d+\.xml$/.test(p)).sort();
  const tplTableStyle = tplTables.length ? /<tableStyleInfo\b[^>]*name="([^"]+)"/.exec((await tpl.text(tplTables[0]!)) ?? "")?.[1] : undefined;
  let tableStylesBlock = section(xml, "tableStyles");
  if (tplTableStyle) {
    const custom = children(section(tplStylesXml, "tableStyles"), "tableStyle").find((t) => t.includes(`name="${tplTableStyle}"`));
    if (custom) {
      const tplDxfs = children(section(tplStylesXml, "dxfs"), "dxf");
      const offset = dxfs.length;
      dxfs.push(...tplDxfs);
      const shifted = custom.replace(/dxfId="(\d+)"/g, (_m, n: string) => `dxfId="${Number(n) + offset}"`);
      const list = [...children(tableStylesBlock, "tableStyle"), shifted];
      const head = /<tableStyles\b([^>]*?)\/?>/.exec(tableStylesBlock ?? "<tableStyles>")?.[1]?.replace(/\scount="\d+"/, "") ?? "";
      tableStylesBlock = `<tableStyles count="${list.length}"${head}>${list.join("")}</tableStyles>`;
    }
    for (const part of out.parts.filter((p) => /^xl\/tables\/table\d+\.xml$/.test(p))) {
      const t = (await out.text(part))!;
      out.set(part, t.replace(/(<tableStyleInfo\b[^>]*name=")[^"]*"/, (_m: string, g1: string) => `${g1}${escapeAttr(tplTableStyle)}"`));
    }
  }

  xml = setSection(xml, "numFmts", numFmts, after("numFmts"));
  xml = setSection(xml, "fonts", fonts, after("fonts"));
  xml = setSection(xml, "fills", fills, after("fills"));
  xml = setSection(xml, "borders", borders, after("borders"));
  xml = setSection(xml, "cellStyleXfs", styleXfs, after("cellStyleXfs"));
  xml = setSection(xml, "cellXfs", cellXfs, after("cellXfs"));
  xml = setSection(xml, "cellStyles", cellStyles, after("cellStyles"));
  xml = setSection(xml, "dxfs", dxfs, after("dxfs"));
  if (tableStylesBlock) xml = xml.replace(section(xml, "tableStyles") ?? "<tableStyles/>", () => tableStylesBlock!);
  if (numFmts.length === 0) xml = xml.replace(/<numFmts count="0"><\/numFmts>/, "");
  out.set("xl/styles.xml", xml);

  // Chart series colours become theme accents. Slices lose their fixed colours, so a pie takes the accents too.
  for (const part of out.parts.filter((p) => /^xl\/charts\/chart\d+\.xml$/.test(p))) {
    const chart = (await out.text(part))!;
    let n = 0;
    const next = replaceBetween(chart, "<c:dPt>", "</c:dPt>", () => "").replace(/<c:ser>[\s\S]*?<\/c:ser>/g, (ser) => {
      const accent = `accent${(n++ % 6) + 1}`;
      return ser.replace(/(<c:ser>[\s\S]*?<c:spPr>[\s\S]*?)<a:srgbClr val="[0-9A-Fa-f]{6}"\s*\/>/, (_m: string, g1: string) => `${g1}<a:schemeClr val="${accent}"/>`);
    });
    if (next !== chart) out.set(part, next);
  }

  if (added.length) notes.push({ message: `Cell styles from the template: ${added.join(", ")}.` });
  await setMainContentType(out, "xl/workbook.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml");
  await setCoreProperties(out, spec.title, undefined);
  return { bytes: await out.write(), notes };
}

const escapeAttr = (s: string) => s.replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;");

import { luminance, PALETTE, splitPlaceholders } from "@vatsonai/office-spec";
import { rasteriseSvg } from "@vatsonai/office-render";
import JSZip from "jszip";
import { chartPalette, mix, textOn } from "./layout";
import { sliceLabels } from "./round-chart";

// Zip post-pass over pptxgenjs output: drop content-type overrides that point
// at parts the engine never wrote (it declares one slideMaster override per
// slide), put the presentation part's lists in schema order, stamp the deck language on every run (tables and end-of-paragraph
// marks come out without `lang`, the slide-number field as en-US), tidy placeholder tags,
// set the bullet font, and give charts a language, square corners and the deck's body font. Shape
// ids are made unique per part: the engine hardcodes the slide-number
// placeholder as id 25, which a slide with 24+ shapes (a six-step timeline
// with bodies) already used, and a duplicate id is a package error. The
// workbooks embedded behind charts lose the engine's name as their author.

/** The deck's look, written into the theme part so new shapes, charts and slides made in PowerPoint match. */
export interface DeckThemeParts {
  headFont: string;
  colors: { ink: string; paper: string; accent: string; accent2: string; muted: string };
}

export async function postProcessDeck(bytes: Uint8Array, lang: string, bodyFont: string, theme?: DeckThemeParts): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes);
  const parts = new Set(Object.keys(zip.files).filter((n) => !zip.files[n].dir));

  if (theme) {
    for (const part of [...parts].filter((p) => /^ppt\/theme\/theme\d+\.xml$/.test(p))) {
      const xml = await zip.file(part)!.async("string");
      const next = deckTheme(xml, theme, bodyFont);
      if (next !== xml) zip.file(part, next);
    }
  }

  const ctFile = zip.file("[Content_Types].xml");
  if (ctFile) {
    const ct = await ctFile.async("string");
    const next = ct.replace(/<Override\b[^>]*PartName="\/([^"]+)"[^>]*\/>/g, (tag, part: string) =>
      parts.has(part) ? tag : "",
    );
    if (next !== ct) zip.file("[Content_Types].xml", next);
  }

  const presFile = zip.file("ppt/presentation.xml");
  if (presFile) {
    const pres = await presFile.async("string");
    const next = presentationOrder(pres);
    if (next !== pres) zip.file("ppt/presentation.xml", next);
  }

  const textParts = [...parts].filter((p) =>
    /^ppt\/(?:slides\/slide|notesSlides\/notesSlide|notesMasters\/notesMaster|slideLayouts\/slideLayout|slideMasters\/slideMaster)\d+\.xml$/.test(p),
  );
  for (const part of textParts) {
    const xml = await zip.file(part)!.async("string");
    const next = markPlaceholders(uniqueShapeIds(tidyPlaceholders(bulletFont(onePPr(stampLang(xml, lang)), bodyFont))));
    if (next !== xml) zip.file(part, next);
  }

  const frames = await chartFrames(zip, [...parts]);
  for (const part of [...parts].filter((p) => /^ppt\/charts\/chart\d+\.xml$/.test(p))) {
    const xml = await zip.file(part)!.async("string");
    const next = stackLabels(sliceLabels(waterfallBase(fixChart(xml, lang, bodyFont)), frames.get(part)));
    if (next !== xml) zip.file(part, next);
  }

  await svgFallbacks(zip, [...parts]);

  for (const part of [...parts].filter((p) => /^ppt\/embeddings\/[^/]+\.xlsx$/.test(p))) {
    zip.file(part, await clearEmbeddedAuthor(await zip.file(part)!.async("uint8array")));
  }

  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE", compressionOptions: { level: 6 } });
}

/** Size in inches of the frame each chart part is shown in. */
async function chartFrames(zip: JSZip, parts: readonly string[]): Promise<Map<string, { w: number; h: number }>> {
  const out = new Map<string, { w: number; h: number }>();
  for (const slide of parts.filter((p) => /^ppt\/slides\/slide\d+\.xml$/.test(p))) {
    const rels = (await zip.file(slide.replace(/slides\/(slide\d+\.xml)$/, "slides/_rels/$1.rels"))?.async("string")) ?? "";
    for (const frame of between(await zip.file(slide)!.async("string"), "<p:graphicFrame>", "</p:graphicFrame>")) {
      const size = /<a:ext cx="(\d+)" cy="(\d+)"/.exec(frame);
      const id = /<c:chart\b[^>]*\br:id="([^"]+)"/.exec(frame)?.[1];
      const chart = id && new RegExp(`\\bId="${id}"[^>]*\\bTarget="[^"]*?(charts/chart\\d+\\.xml)"`).exec(rels)?.[1];
      if (size && chart) out.set(`ppt/${chart}`, { w: Number(size[1]) / 914_400, h: Number(size[2]) / 914_400 });
    }
  }
  return out;
}

/**
 * The engine writes an SVG picture as a PNG blip with an `svgBlip` extension,
 * but in Node its PNG is a "broken image" stand-in, which every reader
 * without SVG support (LibreOffice, older PowerPoint, previews) shows. Each
 * such PNG is replaced by the SVG drawn with resvg, at twice the picture's
 * size on a 96 dpi screen.
 */
export async function svgFallbacks(zip: JSZip, parts: readonly string[]): Promise<number> {
  let done = 0;
  for (const slide of parts.filter((p) => /^ppt\/slides\/slide\d+\.xml$/.test(p))) {
    const xml = await zip.file(slide)!.async("string");
    if (!xml.includes("svgBlip")) continue;
    const rels = (await zip.file(slide.replace(/slides\/(slide\d+\.xml)$/, "slides/_rels/$1.rels"))?.async("string")) ?? "";
    const target = (id: string) => {
      const t = new RegExp(`<Relationship\\b[^>]*\\bId="${id}"[^>]*\\bTarget="([^"]+)"`).exec(rels)?.[1] ?? new RegExp(`<Relationship\\b[^>]*\\bTarget="([^"]+)"[^>]*\\bId="${id}"`).exec(rels)?.[1];
      return t ? `ppt/${t.replace(/^\.\.\//, "")}` : undefined;
    };
    for (const pic of xml.match(/<p:pic>[\s\S]*?<\/p:pic>/g) ?? []) {
      const png = /<a:blip r:embed="([^"]+)"/.exec(pic)?.[1];
      const svg = /<asvg:svgBlip\b[^>]*r:embed="([^"]+)"/.exec(pic)?.[1];
      const cx = Number(/<a:ext cx="(\d+)"/.exec(pic)?.[1] ?? 0);
      const pngPart = png && target(png);
      const svgPart = svg && target(svg);
      if (!pngPart || !svgPart || !zip.file(svgPart)) continue;
      const width = Math.min(2400, Math.max(64, Math.round((cx / 914_400) * 96 * 2)));
      try {
        zip.file(pngPart, await rasteriseSvg(await zip.file(svgPart)!.async("string"), width));
        done++;
      } catch {
        // A broken SVG keeps the stand-in.
      }
    }
  }
  return done;
}

/**
 * The theme part: pptxgenjs keeps the default Office colours and fonts there
 * while every slide hard-codes the spec's. Text and background become ink and
 * paper, the six accents follow the chart palette, and the heading and body
 * fonts are the spec's, so the colour menu, new charts and new slides match.
 */
export function deckTheme(xml: string, theme: DeckThemeParts, bodyFont: string): string {
  const c = theme.colors;
  const accents = chartPalette(c, 6);
  const slots: Record<string, string> = {
    dk1: c.ink,
    lt1: c.paper,
    dk2: mix(c.ink, c.accent, 0.3),
    lt2: mix(c.paper, c.accent, 0.08),
    accent1: accents[0]!,
    accent2: accents[1]!,
    accent3: accents[2]!,
    accent4: accents[3]!,
    accent5: accents[4]!,
    accent6: accents[5]!,
  };
  let out = xml;
  for (const [slot, hex] of Object.entries(slots)) {
    out = out.replace(new RegExp(`<a:${slot}>[\\s\\S]*?</a:${slot}>`), `<a:${slot}><a:srgbClr val="${hex.toUpperCase()}"/></a:${slot}>`);
  }
  const font = (tag: string, face: string) => {
    out = out.replace(new RegExp(`(<a:${tag}>\\s*<a:latin\\b[^>]*?\\btypeface=)"[^"]*"`), `$1"${escapeAttr(face)}"`);
  };
  font("majorFont", theme.headFont);
  font("minorFont", bodyFont);
  return out;
}

/**
 * The invisible base of a waterfall (stacked columns whose first series is
 * named U+2063): no fill, no line, no legend entry.
 */
export function waterfallBase(xml: string): string {
  const first = between(xml, "<c:ser>", "</c:ser>")[0];
  if (!first?.includes("<c:v>\u2063</c:v>")) return xml;
  // No fill, no line and no value labels: the base is only there to lift the other bars.
  const hidden = replaceFirst(replaceFirst(first, "<c:spPr>", "</c:spPr>", "<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>"), "<c:dLbls>", "</c:dLbls>", '<c:dLbls><c:delete val="1"/></c:dLbls>');
  let out = xml.replace(first, () => hidden);
  // The decrease series holds the size of each fall: its labels read as a minus.
  const sers = between(out, "<c:ser>", "</c:ser>");
  const down = sers[3];
  if (down) {
    const signed = down.replace(/(<c:dLbls>\s*<c:numFmt formatCode=")([^"]*)"/, (_m, head: string, code: string) => `${head}${code.split(";").map((part) => (part ? `\\-${part}` : part)).join(";")}"`);
    out = out.replace(down, () => signed);
  }
  if (!/<c:legendEntry>/.test(out)) out = out.replace(/(<c:legend>\s*<c:legendPos [^>]*\/>)/, "$1<c:legendEntry><c:idx val=\"0\"/><c:delete val=\"1\"/></c:legendEntry>");
  return out;
}

/**
 * Value labels inside stacked bars: the text colour that reads on the bar, on a
 * box in the bar's colour. The box only shows where a bar is thinner than its
 * label. A number format that hides zeros gets a box per point, so an empty
 * label draws none and a value typed in later still has its label.
 */
export function stackLabels(xml: string): string {
  return xml.replace(/<c:barChart>[\s\S]*?<\/c:barChart>/g, (group) => {
    if (!/<c:grouping val="(?:stacked|percentStacked)"\/>/.test(group)) return group;
    return group.replace(/<c:ser>[\s\S]*?<\/c:ser>/g, (ser) => {
      const fill = /<c:spPr>\s*<a:solidFill>\s*<a:srgbClr val="([0-9A-Fa-f]{6})"/.exec(ser)?.[1];
      const labels = between(ser, "<c:dLbls>", "</c:dLbls>")[0];
      if (!fill || !labels?.includes('<c:showVal val="1"/>')) return ser;
      const inner = labels
        .slice("<c:dLbls>".length, -"</c:dLbls>".length)
        .replace(/(<a:defRPr\b[^>]*>\s*<a:solidFill>\s*<a:srgbClr val=")[0-9A-Fa-f]{6}/, (_m, head: string) => head + textOn(fill));
      const boxed = inner.replace(/<c:numFmt\b[^>]*\/>/, (tag) => `${tag}<c:spPr><a:solidFill><a:srgbClr val="${fill}"/></a:solidFill></c:spPr>`);
      const hidesZeros = /<c:numFmt formatCode="[^";]*;[^";]*;;/.test(inner);
      const point = boxed.replace(/<c:showLeaderLines\b[^>]*\/>/, "");
      const points = hidesZeros ? shownPoints(ser).map((idx) => `<c:dLbl><c:idx val="${idx}"/>${point}</c:dLbl>`).join("") : "";
      return ser.replace(labels, () => `<c:dLbls>${hidesZeros ? points + inner : boxed}</c:dLbls>`);
    });
  });
}

/** Indexes of the points of a series whose saved value is not zero. */
function shownPoints(ser: string): string[] {
  const values = between(ser, "<c:val>", "</c:val>")[0] ?? "";
  return [...values.matchAll(/<c:pt idx="(\d+)"><c:v>([^<]*)<\/c:v>/g)].filter((m) => Number(m[2]) !== 0).map((m) => m[1]!);
}

/**
 * Bullet characters in the body font. pptxgenjs writes `<a:buChar>` with no
 * `<a:buFont>`; PowerPoint then draws the bullet in the text's font, but
 * LibreOffice falls back to its symbol font, whose dot sits well above the
 * middle of the lower-case letters. Naming the body font gives both the same
 * glyph. Schema order puts `buFont` right before `buChar`.
 */
export function bulletFont(xml: string, bodyFont: string): string {
  return xml.replace(/(<a:buFont\b[^>]*\/>)?<a:buChar\b/g, (match, font: string | undefined) =>
    font ? match : `<a:buFont typeface="${escapeAttr(bodyFont)}"/><a:buChar`,
  );
}

/** Empties the author fields of an embedded chart workbook. */
export async function clearEmbeddedAuthor(bytes: Uint8Array): Promise<Uint8Array> {
  const book = await JSZip.loadAsync(bytes);
  const core = book.file("docProps/core.xml");
  if (!core) return bytes;
  const xml = await core.async("string");
  const next = clearAuthor(xml);
  if (next === xml) return bytes;
  book.file("docProps/core.xml", next);
  return book.generateAsync({ type: "uint8array", compression: "DEFLATE", compressionOptions: { level: 6 } });
}

/** `dc:creator` and `cp:lastModifiedBy` emptied in a core properties part. */
export function clearAuthor(xml: string): string {
  return xml
    .replace(/<dc:creator>[^<]*<\/dc:creator>/g, "<dc:creator></dc:creator>")
    .replace(/<cp:lastModifiedBy>[^<]*<\/cp:lastModifiedBy>/g, "<cp:lastModifiedBy></cp:lastModifiedBy>");
}

/**
 * The compiler asks for level category labels with a full turn: pptxgenjs drops
 * a rotation of 0, and without one the program is free to tilt the labels.
 */
export const LEVEL_LABELS_DEG = 360;

/**
 * Chart parts: pptxgenjs writes no `<c:lang>` and turns `roundedCorners` on (a
 * rounded frame around the chart in PowerPoint). Schema order is date1904, lang,
 * roundedCorners. Every typeface the compiler asks for is the body font, but the
 * pie/doughnut series-level `c:dLbls` text is hardcoded to Arial by the engine
 * (PowerPoint falls back to it for any label without its own `c:dLbl`): any
 * Arial left in a chart part is the engine's, so it becomes the body font.
 */
export function fixChart(xml: string, lang: string, bodyFont: string): string {
  let out = chartSchema(stampLang(xml, lang))
    .replaceAll(`<a:bodyPr rot="${LEVEL_LABELS_DEG * 60_000}"/>`, '<a:bodyPr rot="0" vert="horz"/>')
    .replace(/<c:roundedCorners val="1"\/>/, '<c:roundedCorners val="0"/>')
    .replace(/(<a:(?:latin|ea|cs)\b[^>]*\btypeface=)"Arial"/g, `$1"${escapeAttr(bodyFont)}"`);
  if (/<c:lang\b[^>]*\/>/.test(out)) {
    out = out.replace(/<c:lang\b[^>]*\/>/, `<c:lang val="${lang}"/>`);
  } else if (/<c:date1904\b[^>]*\/>/.test(out)) {
    out = out.replace(/(<c:date1904\b[^>]*\/>)/, `$1<c:lang val="${lang}"/>`);
  } else {
    out = out.replace(/(<c:chartSpace\b[^>]*>)/, `$1<c:lang val="${lang}"/>`);
  }
  return out;
}

/**
 * pptxgenjs writes `<p:notesMasterIdLst>` after `<p:sldIdLst>`; the
 * presentation schema wants it right after `<p:sldMasterIdLst>`.
 */
export function presentationOrder(xml: string): string {
  const notes = /<p:notesMasterIdLst\b[\s\S]*?<\/p:notesMasterIdLst>|<p:notesMasterIdLst\b[^>]*\/>/.exec(xml)?.[0];
  const masters = /<\/p:sldMasterIdLst>/.exec(xml);
  if (!notes || !masters || xml.indexOf(notes) < masters.index) return xml;
  const without = xml.replace(notes, "");
  const at = without.indexOf("</p:sldMasterIdLst>") + "</p:sldMasterIdLst>".length;
  return without.slice(0, at) + notes + without.slice(at);
}

/**
 * Places where pptxgenjs breaks the chart schema (ECMA-376 dml-chart.xsd):
 * every 2D bar, line and area group names a third axis id (the series axis of
 * a 3D chart) that no axis defines, and a line group leaves out the
 * `<c:grouping>` its schema requires first. Drop axis ids no axis defines from
 * 2D groups and give a line group the standard grouping. Every series also
 * gets `<c:invertIfNegative>`, which only a bar series may carry, and a line
 * series has its marker after its labels.
 */
export function chartSchema(xml: string): string {
  const defined = new Set([...xml.matchAll(/<c:(?:catAx|valAx|dateAx|serAx)>\s*<c:axId val="(\d+)"/g)].map((m) => m[1]));
  return xml.replace(/<c:(barChart|lineChart|areaChart|scatterChart|radarChart)>([\s\S]*?)<\/c:\1>/g, (_whole, group: string, body: string) => {
    let next = body.replace(/<c:axId val="(\d+)"\/>/g, (tag, id: string) => (defined.has(id) ? tag : ""));
    if (group !== "barChart") next = next.replace(/<c:invertIfNegative\b[^>]*\/>/g, "");
    if (group === "lineChart" || group === "radarChart") next = next.replace(/<c:ser>[\s\S]*?<\/c:ser>/g, markerFirst);
    if (group === "lineChart" && !/^\s*<c:grouping\b/.test(next)) next = `<c:grouping val="standard"/>${next}`;
    return `<c:${group}>${next}</c:${group}>`;
  });
}

/** A line series lists its marker before its data points and labels; pptxgenjs writes it after the labels. */
function markerFirst(ser: string): string {
  const marker = /<c:marker>[\s\S]*?<\/c:marker>/.exec(ser)?.[0];
  if (!marker) return ser;
  const rest = ser.replace(marker, "");
  const at = rest.search(/<c:(?:dPt|dLbls|trendline|errBars|cat|val|smooth|extLst)\b/);
  return at < 0 ? ser : rest.slice(0, at) + marker + rest.slice(at);
}

/**
 * pptxgenjs writes paragraph properties before every run of a paragraph with
 * several runs; `a:pPr` is only valid as a paragraph's first child, so the
 * ones after a run or a line break are dropped (the first one stays).
 */
export function onePPr(xml: string): string {
  return xml.replace(/(<\/a:r>|<a:br\b[^>]*\/>|<\/a:br>|<\/a:fld>)\s*(?:<a:pPr\b[^>]*\/>|<a:pPr\b[^>]*>[\s\S]*?<\/a:pPr>)/g, "$1");
}

/**
 * pptxgenjs writes `<p:ph>` across several lines with tabs, and marks slide-level
 * placeholders `hasCustomPrompt` (a layout-only flag). Collapse to one clean tag.
 */
export function tidyPlaceholders(xml: string): string {
  return xml.replace(/<p:ph\b([^>]*?)\/>/g, (_tag, attrs: string) => {
    const clean = attrs.replace(/\s*hasCustomPrompt="1"/, "").replace(/\s+/g, " ").trim();
    return clean ? `<p:ph ${clean}/>` : "<p:ph/>";
  });
}

/** Placeholder runs: bold dark red text on light slides, light coral on dark ones (cover, section, header rows). No fill or box. */
export const PLACEHOLDER_COLOR = PALETTE.placeholder;
export const PLACEHOLDER_ON_DARK = PALETTE.placeholderOnDark;

/**
 * Splits every run whose text holds `[[x]]` into runs, the placeholder ones
 * bold in the placeholder colour. The run's own text colour tells the
 * background: light text sits on a dark fill, so the placeholder turns light
 * coral there instead of dark red. Done on the XML so it covers every text the
 * compiler writes: titles, bullets, table cells, stats, notes.
 */
export function markPlaceholders(xml: string): string {
  if (!xml.includes("[[")) return xml;
  return xml.replace(/<a:r>(<a:rPr\b[^>]*?(?:\/>|>[\s\S]*?<\/a:rPr>))?<a:t>([^<]*)<\/a:t><\/a:r>/g, (whole, rPr: string | undefined, text: string) => {
    if (!/\[\[[^[\]]{1,200}\]\]/.test(text)) return whole;
    const props = rPr ?? "<a:rPr/>";
    return splitPlaceholders(text)
      .filter((p) => p.text !== "")
      .map((p) => `<a:r>${p.placeholder ? placeholderProps(props) : (rPr ?? "")}<a:t>${p.text}</a:t></a:r>`)
      .join("");
  });
}

function placeholderProps(rPr: string): string {
  const own = /<a:solidFill>\s*<a:srgbClr val="([0-9A-Fa-f]{6})"/.exec(rPr)?.[1];
  // Light text (luminance over 0.5) means a dark background.
  const color = own && luminance(own) > 0.5 ? PLACEHOLDER_ON_DARK : PLACEHOLDER_COLOR;
  const fill = `<a:solidFill><a:srgbClr val="${color}"/></a:solidFill>`;
  let open = /^<a:rPr\b[^>]*?\/>$/.test(rPr) ? rPr.replace(/\/>$/, ">") : /^<a:rPr\b[^>]*>/.exec(rPr)![0];
  open = open.replace(/\s*\bb="[01]"/, "").replace(/^<a:rPr\b/, '<a:rPr b="1"');
  const inner = rPr.endsWith("/>") ? "" : rPr.slice(/^<a:rPr\b[^>]*>/.exec(rPr)![0].length, -"</a:rPr>".length);
  let rest = inner.replace(/<a:solidFill>[\s\S]*?<\/a:solidFill>/, "").replace(/<a:highlight>[\s\S]*?<\/a:highlight>/, "");
  // Schema order: ln, fill, effect, highlight, ..., latin/ea/cs.
  const take = (re: RegExp) => {
    const hit = re.exec(rest)?.[0] ?? "";
    rest = rest.replace(hit, "");
    return hit;
  };
  const ln = take(/<a:ln\b[\s\S]*?(?:\/>|<\/a:ln>)/);
  return `${open}${ln}${fill}${rest}</a:rPr>`;
}

/** Renumbers every repeated `<p:cNvPr id>` in a part past the highest id in use; the first holder keeps it. */
export function uniqueShapeIds(xml: string): string {
  const ids = [...xml.matchAll(/<p:cNvPr\b[^>]*?\bid="(\d+)"/g)].map((m) => Number(m[1]));
  let next = Math.max(0, ...ids);
  const seen = new Set<number>();
  return xml.replace(/(<p:cNvPr\b[^>]*?\bid=")(\d+)"/g, (_tag, head: string, id: string) => {
    const n = Number(id);
    if (!seen.has(n)) {
      seen.add(n);
      return `${head}${id}"`;
    }
    next += 1;
    seen.add(next);
    return `${head}${next}"`;
  });
}

/**
 * Sets `lang` on every `<a:rPr>` / `<a:endParaRPr>`: a deck has one language, and
 * pptxgenjs hardcodes `en-US` on some runs (the slide-number field) or omits it.
 * A `<a:defRPr>` that already names a language gets the deck's: pptxgenjs writes
 * `en-US` into the master's default style, a layout title and the notes master,
 * which is what PowerPoint proofs text typed into the deck against.
 */
export function stampLang(xml: string, lang: string): string {
  return xml
    .replace(/<a:(rPr|endParaRPr)\b([^>]*?)(\/?)>/g, (_tag, name: string, attrs: string, close: string) => {
      const rest = attrs.replace(/\s*\blang="[^"]*"/, "");
      return `<a:${name} lang="${lang}"${rest}${close}>`;
    })
    .replace(/(<a:defRPr\b[^>]*?\blang=")[^"]*"/g, `$1${lang}"`);
}

function escapeAttr(value: string): string {
  return value.replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;");
}

/** Every `open…close` span in order, found by plain search so the time stays linear. */
function between(xml: string, open: string, close: string): string[] {
  const out: string[] = [];
  let from = 0;
  for (;;) {
    const a = xml.indexOf(open, from);
    if (a < 0) return out;
    const z = xml.indexOf(close, a + open.length);
    if (z < 0) return out;
    out.push(xml.slice(a, z + close.length));
    from = z + close.length;
  }
}

/** Replaces the first `open…close` span with `text`. */
function replaceFirst(xml: string, open: string, close: string, text: string): string {
  const a = xml.indexOf(open);
  const z = a < 0 ? -1 : xml.indexOf(close, a + open.length);
  return z < 0 ? xml : xml.slice(0, a) + text + xml.slice(z + close.length);
}

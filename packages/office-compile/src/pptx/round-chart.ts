import { textOn, textWidth } from "./layout";

/** Legend text size on deck charts, in points. */
export const LEGEND_PT = 14;
/** Size of the values and shares on a deck chart, in points. */
export const VALUE_LABEL_PT = 14;
/** Legend swatch, its spacing and padding beside the longest label. */
const LEGEND_KEY_IN = 0.45;
/** Space kept between the pie and its legend, and round the pair. */
const PIE_LEGEND_GAP_IN = 0.3;
/** Space kept round the plot for the shares that stand outside it. */
const OUTSIDE_IN = 0.4;
/** Added to the estimated width of a share: the wide percent sign and the padding PowerPoint gives a label. */
const SHARE_PADDING_IN = 0.15;
/** A plot smaller than this keeps the program's own layout. */
const MIN_PLOT_IN = 1;
/** Where the middle of a slice lies, as a share of the radius. The hole of a doughnut is 55%. */
const PIE_MIDDLE = 0.5;
const RING_MIDDLE = 0.775;

function legendWidth(categories: readonly string[]): number {
  return Math.max(0, ...categories.map((cat) => textWidth(cat, LEGEND_PT))) + LEGEND_KEY_IN;
}

/**
 * Frame for a pie or doughnut with its legend on the right. A round plot keeps
 * its aspect, and Office and LibreOffice centre it in what the legend leaves
 * while pinning the legend to the frame's right edge, so a full-width frame
 * drew the legend about 3 in from the pie (office-render `detachedPieLegends`).
 * The frame is cut to the pie (its height) plus the legend's measured width and
 * centred in the body, so pie and key read as one figure.
 */
export function roundChartBox(box: { x: number; y: number; w: number; h: number }, categories: readonly string[]) {
  const w = Math.min(box.w, box.h + PIE_LEGEND_GAP_IN * 3 + legendWidth(categories));
  return { ...box, x: box.x + (box.w - w) / 2, w };
}

interface ShareLabel {
  /** Direction of the middle of the slice, clockwise from the top. */
  angle: number;
  halfSlice: number;
  w: number;
  h: number;
}

/** Centre of a label that touches the pie from outside (`side` 1) or inside (`side` -1). */
function atEdge(label: ShareLabel, angle: number, radius: number, side: 1 | -1) {
  const [sin, cos] = [Math.sin(angle), Math.cos(angle)];
  const r = radius + side * ((label.w / 2) * Math.abs(sin) + (label.h / 2) * Math.abs(cos));
  return { r, x: r * sin, y: -r * cos };
}

function fitsInside(label: ShareLabel, radius: number, doughnut: boolean): boolean {
  const r = doughnut ? radius * RING_MIDDLE : atEdge(label, label.angle, radius, -1).r;
  const across = (label.w / 2) * Math.abs(Math.cos(label.angle)) + (label.h / 2) * Math.abs(Math.sin(label.angle));
  return label.halfSlice >= Math.PI / 2 || across <= r * label.halfSlice;
}

/** Turns labels away from their neighbours in small steps until none overlap. */
function spread(labels: readonly ShareLabel[], radius: number): number[] {
  const angles = labels.map((label) => label.angle);
  if (labels.length < 2) return angles;
  const step = 0.005;
  for (let round = 0; round < 2000; round++) {
    let moved = false;
    for (let i = 0; i < labels.length; i++) {
      const j = (i + 1) % labels.length;
      const gap = angles[j]! - angles[i]! + (j === 0 ? 2 * Math.PI : 0);
      if (gap > Math.PI) continue;
      const a = atEdge(labels[i]!, angles[i]!, radius, 1);
      const b = atEdge(labels[j]!, angles[j]!, radius, 1);
      if (Math.abs(a.x - b.x) >= (labels[i]!.w + labels[j]!.w) / 2 || Math.abs(a.y - b.y) >= (labels[i]!.h + labels[j]!.h) / 2) continue;
      angles[i]! -= step;
      angles[j]! += step;
      moved = true;
    }
    if (!moved) break;
  }
  return angles;
}

export interface OutsideShares {
  /** Plot area as fractions of the chart frame. */
  plot: { x: number; y: number; w: number; h: number };
  /** Offset of each outside label from the middle of its slice, as fractions of the chart frame, by slice index. */
  offsets: Map<number, { x: number; y: number }>;
}

/**
 * Places the shares that are too wide for their slice outside the pie, side by
 * side. Undefined when every share fits, so the program lays out the chart.
 */
export function outsideShares(values: readonly number[], categories: readonly string[], frame: { w: number; h: number }, doughnut: boolean): OutsideShares | undefined {
  const total = values.reduce((sum, v) => sum + Math.abs(v), 0);
  if (!total) return undefined;
  let before = 0;
  const labels = values.map((v): ShareLabel => {
    const share = Math.abs(v) / total;
    const angle = (before + share / 2) * 2 * Math.PI;
    before += share;
    return { angle, halfSlice: share * Math.PI, w: textWidth(`${Math.round(share * 100)}%`, VALUE_LABEL_PT) + SHARE_PADDING_IN, h: (VALUE_LABEL_PT * 1.2) / 72 + 0.04 };
  });
  const free = frame.w - legendWidth(categories);
  if (labels.every((label) => fitsInside(label, Math.min(frame.h, free) / 2, doughnut))) return undefined;

  const legendGap = 2 * PIE_LEGEND_GAP_IN;
  const side = Math.min(frame.h - 2 * OUTSIDE_IN, free - OUTSIDE_IN - legendGap);
  if (side < MIN_PLOT_IN) return undefined;
  const radius = side / 2;
  const outside = labels.flatMap((label, i) => (fitsInside(label, radius, doughnut) ? [] : [{ label, i }]));
  const angles = spread(outside.map((o) => o.label), radius + 0.03);
  const offsets = new Map(
    outside.map(({ label, i }, n) => {
      const to = atEdge(label, angles[n]!, radius + 0.03, 1);
      const middle = radius * (doughnut ? RING_MIDDLE : PIE_MIDDLE);
      return [i, { x: (to.x - middle * Math.sin(label.angle)) / frame.w, y: (to.y + middle * Math.cos(label.angle)) / frame.h }];
    }),
  );
  return { plot: { x: (free - legendGap - side) / frame.w, y: (frame.h - side) / 2 / frame.h, w: side / frame.w, h: side / frame.h }, offsets };
}

/**
 * Shares on a pie or doughnut: the text colour that reads on the slice, on a box
 * in the colour of the slice. The box shows where a label leaves its slice, and
 * then tells which slice it belongs to. pptxgenjs gives all labels one colour.
 */
export function sliceLabels(xml: string, frame?: { w: number; h: number }): string {
  const group = /<c:(pieChart|doughnutChart)>[\s\S]*?<\/c:\1>/.exec(xml);
  if (!group) return xml;
  const doughnut = group[1] === "doughnutChart";
  const fills = new Map([...group[0].matchAll(/<c:dPt>\s*<c:idx val="(\d+)"\/>[\s\S]*?<a:srgbClr val="([0-9A-Fa-f]{6})"/g)].map((m) => [Number(m[1]), m[2]!]));
  const points = (tag: string) => {
    const cache = new RegExp(`<c:${tag}>[\\s\\S]*?</c:${tag}>`).exec(group[0])?.[0] ?? "";
    const out: string[] = Array.from({ length: Number(/<c:ptCount val="(\d+)"/.exec(cache)?.[1] ?? 0) }, () => "");
    for (const m of cache.matchAll(/<c:pt idx="(\d+)"><c:v>([^<]*)<\/c:v>/g)) out[Number(m[1])] = m[2]!;
    return out;
  };
  const shares = frame && outsideShares(points("val").map((v) => Number(v) || 0), points("cat"), frame, doughnut);
  const manual = (inner: string) => `<c:layout><c:manualLayout>${inner}</c:manualLayout></c:layout>`;
  const at = (pos: Record<string, number>) => Object.entries(pos).map(([k, v]) => `<c:${k} val="${v.toFixed(5)}"/>`).join("");

  const labelled = group[0].replace(/<c:dLbl>\s*<c:idx val="(\d+)"\/>[\s\S]*?<\/c:dLbl>/g, (label, idx: string) => {
    const fill = fills.get(Number(idx));
    if (!fill) return label;
    const offset = shares?.offsets.get(Number(idx));
    const boxed = label
      .replace(/(<a:defRPr\b[^>]*>\s*<a:solidFill>\s*<a:srgbClr val=")[0-9A-Fa-f]{6}/, (_m, head: string) => head + textOn(fill))
      .replace(/<c:spPr\/>/, `<c:spPr><a:solidFill><a:srgbClr val="${fill}"/></a:solidFill></c:spPr>`);
    if (!offset) return boxed;
    return boxed.replace(/<c:idx\b[^>]*\/>/, (tag) => tag + manual(at(offset))).replace(/<c:dLblPos\b[^>]*\/>/, '<c:dLblPos val="ctr"/>');
  });
  const out = xml.replace(group[0], () => labelled);
  if (!shares) return out;
  return out.replace(/<c:plotArea>\s*<c:layout\/>/, () => `<c:plotArea>${manual(`<c:layoutTarget val="inner"/><c:xMode val="edge"/><c:yMode val="edge"/>${at(shares.plot)}`)}`);
}

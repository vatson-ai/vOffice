import { formatNumber } from "@vatsonai/office-render";
import { textOn, textWidth } from "./layout";
import { VALUE_LABEL_PT } from "./round-chart";

/** Height of a value label with its box, in inches. */
const LABEL_H_IN = (VALUE_LABEL_PT * 1.2) / 72 + 0.04;
/** Padding a label has left and right of its number, in inches. */
const LABEL_PADDING_IN = 0.1;
/** What the category names and the legend take from the height of a column chart, in inches. */
const UNDER_COLUMNS_IN = 0.85;
/** Margins and the space after the category names of a bar chart, in inches. */
const BESIDE_BARS_IN = 0.35;
const CATEGORY_NAME_PT = 13;
/** The value axis of a stack that is not stacked to 100% ends at a round number above the data. */
const AXIS_HEADROOM = 1.1;
/** How much harder a label that fits its segment is to move than one that does not. */
const FITTING_WEIGHT = 8;
/** A smaller shift than this is left out, in inches. */
const MIN_SHIFT_IN = 0.02;
/** Space between the axis line and the label of a category that is all zero, in inches. */
const ZERO_GAP_IN = 0.04;

interface StackLabel {
  /** Middle of the segment along the value axis, in inches. */
  at: number;
  /** Length of the label along the value axis, in inches. */
  size: number;
  fits: boolean;
}

/**
 * Positions that keep the labels of one stack in order and off each other,
 * with the smallest (weighted) total shift: labels that collide form a block,
 * and a block that meets the next one joins it.
 */
function spread(labels: readonly StackLabel[], lo: number, hi: number): number[] {
  const order = labels.map((_, i) => i).sort((a, b) => labels[a]!.at - labels[b]!.at);
  const blocks: { items: number[]; offsets: number[]; length: number; weight: number; start: number }[] = [];
  for (const i of order) {
    const { at, size, fits } = labels[i]!;
    let block = { items: [i], offsets: [0], length: size, weight: fits ? FITTING_WEIGHT : 1, start: at - size / 2 };
    for (let prev = blocks.at(-1); prev && prev.start + prev.length > block.start; prev = blocks.at(-1)) {
      blocks.pop();
      const weight = prev.weight + block.weight;
      block = {
        items: [...prev.items, ...block.items],
        offsets: [...prev.offsets, ...block.offsets.map((o) => o + prev.length)],
        length: prev.length + block.length,
        weight,
        start: (prev.start * prev.weight + (block.start - prev.length) * block.weight) / weight,
      };
    }
    blocks.push(block);
  }
  let floor = lo;
  for (const block of blocks) {
    block.start = Math.max(block.start, floor);
    floor = block.start + block.length;
  }
  let ceiling = hi;
  for (const block of [...blocks].reverse()) {
    block.start = Math.min(block.start, ceiling - block.length);
    ceiling = block.start;
  }
  const out: number[] = [];
  for (const block of blocks) block.items.forEach((i, n) => (out[i] = block.start + block.offsets[n]! + labels[i]!.size / 2));
  return out;
}

/**
 * How far each label moves towards higher values, in inches, by series and
 * category. `values` holds the numbers of each series, `size` gives the length of a label.
 */
function labelShifts(values: readonly (readonly number[])[], lengthIn: number, percent: boolean, size: (v: number) => number): number[][] {
  const sums = (values[0] ?? []).map((_, cat) => {
    const column = values.map((ser) => ser[cat]!);
    const up = column.reduce((sum, v) => sum + Math.max(v, 0), 0);
    const down = column.reduce((sum, v) => sum + Math.min(v, 0), 0);
    const scale = percent ? up - down || 1 : 1;
    return { up: up / scale, down: down / scale, scale };
  });
  const room = percent ? 1 : AXIS_HEADROOM;
  const top = Math.max(0, ...sums.map((s) => s.up)) * room;
  const bottom = Math.min(0, ...sums.map((s) => s.down)) * room;
  const shifts = values.map((ser) => ser.map(() => 0));
  if (top === bottom) return shifts;
  const inches = lengthIn / (top - bottom);
  sums.forEach(({ scale }, cat) => {
    const base = { up: 0, down: 0 };
    const shown = values.flatMap((ser, s) => {
      const v = ser[cat]! / scale;
      if (!v) return [];
      const side = v > 0 ? "up" : "down";
      const at = (base[side] + v / 2) * inches;
      base[side] += v;
      const label = size(ser[cat]!);
      return [{ s, at, size: label, fits: Math.abs(v) * inches >= label }];
    });
    if (shown.reduce((sum, label) => sum + label.size, 0) > lengthIn) return;
    spread(shown, bottom * inches, top * inches).forEach((to, n) => {
      const shift = to - shown[n]!.at;
      if (Math.abs(shift) >= MIN_SHIFT_IN) shifts[shown[n]!.s]![cat] = shift;
    });
  });
  return shifts;
}

const decode = (text: string) => text.replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&amp;/g, "&");

/** The format with nothing for zero, or undefined when it already says how a zero looks. Takes and returns XML text. */
function withoutZeros(code: string): string | undefined {
  const sections = decode(code).replace(/"[^"]*"|\\./g, "").split(";").length;
  if (sections > 2) return undefined;
  return sections === 2 ? `${code};;` : `${code};-${code};;`;
}

/** Cached values of `c:cat` or `c:val` in a series; a missing point is an empty string. */
function cached(ser: string, tag: "cat" | "val"): string[] {
  const cache = new RegExp(`<c:${tag}>[\\s\\S]*?</c:${tag}>`).exec(ser)?.[0] ?? "";
  const out: string[] = Array.from({ length: Number(/<c:ptCount val="(\d+)"/.exec(cache)?.[1] ?? 0) }, () => "");
  for (const m of cache.matchAll(/<c:pt idx="(\d+)"><c:v>([^<]*)<\/c:v>/g)) out[Number(m[1])] = m[2]!;
  return out;
}

/**
 * Value labels inside stacked bars: the text colour that reads on the bar, on a
 * box in the bar's colour. The box only shows where a bar is thinner than its
 * label. Labels of thin neighbours move along the bar until none hides another.
 * A zero has no label, unless its whole category is zero, and a number typed in
 * its place later gets one. The label of an all-zero category stands beside the
 * axis line, on the side of the bars, so it does not cover the category name.
 */
export function stackLabels(xml: string, frame?: { w: number; h: number }): string {
  return xml.replace(/<c:barChart>[\s\S]*?<\/c:barChart>/g, (group) => {
    const grouping = /<c:grouping val="(stacked|percentStacked)"\/>/.exec(group)?.[1];
    if (!grouping) return group;
    const horizontal = group.includes('<c:barDir val="bar"/>');
    const series = group.match(/<c:ser>[\s\S]*?<\/c:ser>/g) ?? [];
    const raw = series.map((ser) => cached(ser, "val"));
    const values = raw.map((ser) => ser.map(Number));
    const code = decode(/<c:dLbls>[\s\S]*?<c:numFmt formatCode="([^"]*)"/.exec(group)?.[1] ?? "General");
    const names = cached(series[0] ?? "", "cat").map((name) => textWidth(decode(name), CATEGORY_NAME_PT));
    const length = frame && (horizontal ? frame.w - Math.min(Math.max(0, ...names), frame.w / 3) - BESIDE_BARS_IN : frame.h - UNDER_COLUMNS_IN);
    // The invisible base of a waterfall has no labels, so its other bars have nothing to collide with.
    const waterfall = series[0]?.includes("<c:v>\u2063</c:v>");
    const size = (v: number) => (horizontal ? textWidth(formatNumber(v, code), VALUE_LABEL_PT) + LABEL_PADDING_IN : LABEL_H_IN);
    const shifts = length && !waterfall ? labelShifts(values, length, grouping === "percentStacked", size) : [];
    const numbers = values.flat();
    const allUnder = numbers.some((v) => v < 0) && !numbers.some((v) => v > 0);
    // With no bar above zero LibreOffice starts this label above the line, not on it: a full label length clears the line from both.
    const zeroShift = allUnder ? -(size(0) + ZERO_GAP_IN) : size(0) / 2 + ZERO_GAP_IN;
    const showsZero = (s: number, cat: number) => values.every((ser) => !ser[cat]) && raw.findIndex((ser) => ser[cat] !== "") === s;

    let s = -1;
    return group.replace(/<c:ser>[\s\S]*?<\/c:ser>/g, (ser) => {
      s++;
      const fill = /<c:spPr>\s*<a:solidFill>\s*<a:srgbClr val="([0-9A-Fa-f]{6})"/.exec(ser)?.[1];
      const labels = /<c:dLbls>[\s\S]*?<\/c:dLbls>/.exec(ser)?.[0];
      if (!fill || !labels?.includes('<c:showVal val="1"/>')) return ser;
      const inner = labels
        .slice("<c:dLbls>".length, -"</c:dLbls>".length)
        .replace(/(<a:defRPr\b[^>]*>\s*<a:solidFill>\s*<a:srgbClr val=")[0-9A-Fa-f]{6}/, (_m, head: string) => head + textOn(fill));
      const box = (text: string) => text.replace(/<c:numFmt\b[^>]*\/>/, (tag) => `${tag}<c:spPr><a:solidFill><a:srgbClr val="${fill}"/></a:solidFill></c:spPr>`);
      const format = /<c:numFmt formatCode="([^"]*)"/.exec(inner)?.[1] ?? "";
      // An empty label would still draw its box, so a format that hides zeros gets a box per point.
      const hidesZeros = formatNumber(0, decode(format)) === "";
      const noZeros = withoutZeros(format);
      const point = (idx: number, body: string, layout = "") => `<c:dLbl><c:idx val="${idx}"/>${layout}${body.replace(/<c:showLeaderLines\b[^>]*\/>/, "")}</c:dLbl>`;
      const points = values[s]!.map((v, idx) => {
        const onlyZero = showsZero(s, idx);
        if (!v && (hidesZeros || !onlyZero)) {
          if (hidesZeros || !noZeros || raw[s]![idx] === "") return "";
          return point(idx, inner.replace(/(<c:numFmt formatCode=")[^"]*/, (_m, head: string) => head + noZeros));
        }
        const shift = onlyZero ? zeroShift : shifts[s]?.[idx];
        if (!shift || !frame) return hidesZeros ? point(idx, box(inner)) : "";
        const [x, y] = horizontal ? [shift / frame.w, 0] : [0, -shift / frame.h];
        return point(idx, box(inner), `<c:layout><c:manualLayout><c:x val="${x.toFixed(5)}"/><c:y val="${y.toFixed(5)}"/></c:manualLayout></c:layout>`);
      });
      return ser.replace(labels, () => `<c:dLbls>${points.join("")}${hidesZeros ? inner : box(inner)}</c:dLbls>`);
    });
  });
}

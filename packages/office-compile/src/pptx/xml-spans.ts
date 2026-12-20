// Spans of XML found by plain search. A lazy pattern such as `<a>[\s\S]*?</a>`
// starts again at each opening tag, so its time grows with the square of the input.

/** The text with every `open…close` span replaced by what `change` returns for it. */
export function replaceBetween(xml: string, open: string, close: string, change: (span: string) => string): string {
  let out = "";
  let from = 0;
  for (;;) {
    const a = xml.indexOf(open, from);
    const z = a < 0 ? -1 : xml.indexOf(close, a + open.length);
    if (z < 0) return out + xml.slice(from);
    out += xml.slice(from, a) + change(xml.slice(a, z + close.length));
    from = z + close.length;
  }
}

/** Every `open…close` span in order. */
export function between(xml: string, open: string, close: string): string[] {
  const out: string[] = [];
  replaceBetween(xml, open, close, (span) => {
    out.push(span);
    return span;
  });
  return out;
}

/** The first `open…close` span, or undefined. */
export function firstBetween(xml: string, open: string, close: string): string | undefined {
  const a = xml.indexOf(open);
  const z = a < 0 ? -1 : xml.indexOf(close, a + open.length);
  return z < 0 ? undefined : xml.slice(a, z + close.length);
}

/** Replaces the first `open…close` span with `text`. */
export function replaceFirst(xml: string, open: string, close: string, text: string): string {
  const span = firstBetween(xml, open, close);
  return span === undefined ? xml : xml.replace(span, () => text);
}

/** Cached values of `c:cat` or `c:val` in a chart series, as XML text; a missing point is an empty string. */
export function cachedPoints(ser: string, tag: "cat" | "val"): string[] {
  const cache = firstBetween(ser, `<c:${tag}>`, `</c:${tag}>`) ?? "";
  const out: string[] = Array.from({ length: Number(/<c:ptCount val="(\d+)"/.exec(cache)?.[1] ?? 0) }, () => "");
  for (const m of cache.matchAll(/<c:pt idx="(\d+)"><c:v>([^<]*)<\/c:v>/g)) out[Number(m[1])] = m[2]!;
  return out;
}

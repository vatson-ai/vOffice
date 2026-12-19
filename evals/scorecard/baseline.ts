// The saved results of the scorecard. The automated gate fails a brief with a
// visible defect; the baseline fails a change that quietly makes a file poorer:
// fewer formulas, charts, headings or words, weaker prose, or a brief that is gone.

import type { BriefScore } from "./run.ts";

/** Metrics where a lower number is worse. */
const KEEP = ["formulas", "charts", "headings", "listItems", "words"] as const;
/** Metrics where a higher number is worse. */
const LIMIT = ["weakProse", "sparsePages", "pages"] as const;

export type Metric = (typeof KEEP)[number] | (typeof LIMIT)[number];
export type Baseline = Record<string, Partial<Record<Metric, number>>>;

type Scored = Pick<BriefScore, "id" | "formulas" | "charts" | "word" | "prose" | "sparsePages" | "pages">;

export function toBaseline(rows: readonly Scored[]): Baseline {
  return Object.fromEntries(
    rows.map((r) => [
      r.id,
      {
        ...(r.formulas === null ? {} : { formulas: r.formulas }),
        charts: r.charts,
        ...(r.word ? { headings: r.word.styledHeadings, listItems: r.word.numbered.number + r.word.numbered.bullet } : {}),
        ...(r.prose ? { words: r.prose.words, weakProse: r.prose.per1000 } : {}),
        sparsePages: r.sparsePages.length,
        pages: r.pages,
      },
    ]),
  );
}

/** Every way `now` is worse than `before`, one line each. New briefs and better numbers are fine. */
export function worseThan(before: Baseline, now: Baseline): string[] {
  const worse: string[] = [];
  for (const [id, old] of Object.entries(before)) {
    const row = now[id];
    if (!row) {
      worse.push(`${id}: the brief is gone`);
      continue;
    }
    for (const m of KEEP) if (old[m] !== undefined && (row[m] ?? 0) < old[m]) worse.push(`${id}: ${m} fell from ${old[m]} to ${row[m] ?? "none"}`);
    for (const m of LIMIT) if (old[m] !== undefined && (row[m] ?? Infinity) > old[m]) worse.push(`${id}: ${m} rose from ${old[m]} to ${row[m] ?? "unknown"}`);
  }
  return worse;
}

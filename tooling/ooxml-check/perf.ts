// Perf budgets: compile, read and preview (level 1) on small, medium and large
// files of each format. `node tooling/ooxml-check/perf.ts` prints the table
// that docs/quality/perf.md records; __tests__/perf.test.ts fails when a
// step goes over its budget. Budgets are generous (several times the numbers
// measured on a laptop) so they catch a step that turns quadratic, not noise.

import { buildDeck, buildDocument, buildWorkbook } from "@vatsonai/office-compile";
import { readText } from "@vatsonai/office-read";
import { previewFile, type OfficeKind } from "@vatsonai/office-render";

export type Size = "small" | "medium" | "large";
export type Step = "compile" | "read" | "preview";

const SCALE: Record<Size, { rows: number; slides: number; blocks: number }> = {
  small: { rows: 20, slides: 5, blocks: 20 },
  medium: { rows: 1_000, slides: 20, blocks: 300 },
  large: { rows: 10_000, slides: 60, blocks: 1_500 },
};

/** Budget in ms per format, size and step. */
export const BUDGET_MS: Record<OfficeKind, Record<Size, Record<Step, number>>> = {
  xlsx: { small: { compile: 2_000, read: 500, preview: 1_000 }, medium: { compile: 5_000, read: 1_000, preview: 2_000 }, large: { compile: 20_000, read: 3_000, preview: 8_000 } },
  pptx: { small: { compile: 3_000, read: 500, preview: 1_000 }, medium: { compile: 6_000, read: 1_000, preview: 2_000 }, large: { compile: 15_000, read: 2_000, preview: 5_000 } },
  docx: { small: { compile: 2_000, read: 500, preview: 1_000 }, medium: { compile: 4_000, read: 1_000, preview: 2_000 }, large: { compile: 10_000, read: 2_000, preview: 5_000 } },
};

async function compile(kind: OfficeKind, size: Size): Promise<Uint8Array> {
  const n = SCALE[size];
  if (kind === "xlsx") {
    const rows = Array.from({ length: n.rows }, (_, i) => [`Item ${i + 1}`, i * 1.5, { formula: `B${i + 2}*2` }]);
    const r = await buildWorkbook(
      { title: "Perf", sheets: [{ name: "Data", title: false, cells: [], tables: [{ at: "A1", columns: [{ header: "Item" }, { header: "Amount", numFmt: "#,##0.00", total: "sum" }, { header: "Double", total: "sum" }], rows, totalsRow: true }] }] },
      { recalc: "never" },
    );
    if (!r.ok) throw new Error(`workbook ${size} did not compile`);
    return r.bytes;
  }
  if (kind === "pptx") {
    const slides = Array.from({ length: n.slides }, (_, i) => ({ kind: "bullets" as const, title: `Slide ${i + 1}`, bullets: [`Point ${i}`, "Another point", { text: "Nested", level: 2 }] }));
    const r = await buildDeck({ title: "Perf", slides }, { render: "never" });
    if (!r.ok) throw new Error(`deck ${size} did not compile`);
    return r.bytes;
  }
  const blocks = Array.from({ length: n.blocks }, (_, i) =>
    i % 3 === 0
      ? { kind: "heading" as const, level: 2 as const, text: `Part ${i}` }
      : i % 3 === 1
        ? { kind: "list" as const, style: "number" as const, items: Array.from({ length: 5 }, (_, j) => ({ text: `Item ${j}`, level: j % 2 })) }
        : { kind: "paragraph" as const, text: "text ".repeat(60) },
  );
  const r = await buildDocument({ title: "Perf", blocks });
  if (!r.ok) throw new Error(`document ${size} did not compile`);
  return r.bytes;
}

async function time<T>(run: () => Promise<T>): Promise<[number, T]> {
  const t0 = performance.now();
  const value = await run();
  return [Math.round(performance.now() - t0), value];
}

export interface PerfRow {
  kind: OfficeKind;
  size: Size;
  bytes: number;
  ms: Record<Step, number>;
}

/** One measured row; the first compile of each format also warms the engine, so it runs twice. */
export async function measure(kind: OfficeKind, size: Size): Promise<PerfRow> {
  if (size === "small") await compile(kind, size);
  const [c, bytes] = await time(() => compile(kind, size));
  const [r] = await time(() => readText(bytes));
  const [p] = await time(() => previewFile(bytes, { kind, draw: false }));
  return { kind, size, bytes: bytes.length, ms: { compile: c, read: r, preview: p } };
}

export const KINDS: OfficeKind[] = ["xlsx", "pptx", "docx"];
export const SIZES: Size[] = ["small", "medium", "large"];

if (import.meta.url === `file://${process.argv[1]}`) {
  console.log("| Format | Size | File | Compile ms | Read ms | Preview ms |\n|---|---|---|---|---|---|");
  for (const kind of KINDS) {
    for (const size of SIZES) {
      const row = await measure(kind, size);
      const kb = `${Math.max(1, Math.round(row.bytes / 1024))} KB`;
      const n = SCALE[size];
      const what = kind === "xlsx" ? `${n.rows} rows` : kind === "pptx" ? `${n.slides} slides` : `${n.blocks} blocks`;
      console.log(`| ${kind} | ${size} (${what}) | ${kb} | ${row.ms.compile} | ${row.ms.read} | ${row.ms.preview} |`);
    }
  }
}

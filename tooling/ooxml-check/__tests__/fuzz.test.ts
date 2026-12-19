import { readText } from "@vatsonai/office-read";
import { previewFile, validatePackage, type OfficeKind } from "@vatsonai/office-render";
import fc from "fast-check";
import { describe, expect, it } from "vitest";
import { deckSpec, documentSpec, largeSpecs, workbookSpec } from "../../../test-fixtures/arbitraries";
import { buildDeck, buildDocument, buildWorkbook } from "@vatsonai/office-compile";

// Property tests: for any spec the generators reach, building never throws
// (a spec the parser rejects comes back as ok: false with issues), what does
// compile is a valid package with no semantic errors, the text reader reads it
// and preview level 1 looks at it without crashing. FUZZ_RUNS sets the runs
// per format (default 30); each property also stops after FUZZ_MS (default
// 40 s) so CI time stays bounded. `pnpm validate:ooxml --tests` checks the
// same outputs against the ECMA-376 schemas.

const RUNS = Number(process.env.FUZZ_RUNS ?? 30);
const TIME = Number(process.env.FUZZ_MS ?? 40_000);
// FUZZ_SEED and FUZZ_PATH replay a failure from a CI log ({ seed, path } in the report).
const replay = process.env.FUZZ_SEED ? { seed: Number(process.env.FUZZ_SEED), path: process.env.FUZZ_PATH } : {};
const params = { numRuns: RUNS, interruptAfterTimeLimit: TIME, markInterruptAsFailure: false, endOnFailure: true, ...replay };

async function checkOutput(bytes: Uint8Array, kind: OfficeKind) {
  const report = await validatePackage(bytes, kind);
  expect(report.issues.filter((i) => i.severity === "error")).toEqual([]);
  const read = await readText(bytes);
  expect(typeof read.text).toBe("string");
  const preview = await previewFile(bytes, { kind, draw: false });
  expect(preview.level).toBe(1);
}

describe("fuzz: build never throws and what compiles is valid", () => {
  it("workbooks", async () => {
    await fc.assert(
      fc.asyncProperty(workbookSpec, async (spec) => {
        const r = await buildWorkbook(spec, { recalc: "never" });
        if (r.ok || r.stage === "formulas") await checkOutput(r.bytes, "xlsx");
        else expect(r.issues.length).toBeGreaterThan(0);
      }),
      params,
    );
  }, TIME + 60_000);

  it("decks", async () => {
    await fc.assert(
      fc.asyncProperty(deckSpec(), async (spec) => {
        const r = await buildDeck(spec, { render: "never" });
        if (r.ok) await checkOutput(r.bytes, "pptx");
        else expect(r.issues.length).toBeGreaterThan(0);
      }),
      params,
    );
  }, TIME + 60_000);

  it("documents", async () => {
    await fc.assert(
      fc.asyncProperty(documentSpec(), async (spec) => {
        const r = await buildDocument(spec);
        if (r.ok) await checkOutput(r.bytes, "docx");
        else expect(r.issues.length).toBeGreaterThan(0);
      }),
      params,
    );
  }, TIME + 60_000);
});

describe("large specs", () => {
  const large = largeSpecs();

  it("a 10 000-row table compiles to a valid workbook", async () => {
    const r = await buildWorkbook(large.workbook, { recalc: "never", evaluate: "never" });
    expect(r.ok).toBe(true);
    if (r.ok) await checkOutput(r.bytes, "xlsx");
  }, 120_000);

  it("60 slides compile; 200 slides are rejected with an issue, not a throw", async () => {
    const ok = await buildDeck(large.deck60, { render: "never" });
    expect(ok.ok).toBe(true);
    if (ok.ok) await checkOutput(ok.bytes, "pptx");
    const over = await buildDeck(large.deck200, { render: "never" });
    expect(over.ok).toBe(false);
  }, 120_000);

  it("1 500 blocks with nested numbered lists compile to a valid document", async () => {
    const r = await buildDocument(large.document);
    expect(r.ok).toBe(true);
    if (r.ok) await checkOutput(r.bytes, "docx");
  }, 120_000);
});

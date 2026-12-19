import { describe, expect, it } from "vitest";
import { BUDGET_MS, KINDS, measure, SIZES } from "../perf";

// Perf guard: each step must stay inside its budget (perf.ts, recorded in
// docs/quality/perf.md). The budgets are several times the measured numbers.

describe("perf budgets", () => {
  for (const kind of KINDS) {
    for (const size of SIZES) {
      it(`${kind} ${size}`, async () => {
        const row = await measure(kind, size);
        for (const step of ["compile", "read", "preview"] as const) {
          expect(row.ms[step], `${kind} ${size} ${step} took ${row.ms[step]} ms; budget ${BUDGET_MS[kind][size][step]} ms`).toBeLessThanOrEqual(BUDGET_MS[kind][size][step]);
        }
      }, 120_000);
    }
  }
});

# Perf budgets

Compile, read and preview (level 1, no drawing) timings for small, medium and large files of each format. The specs and budgets are in `tooling/ooxml-check/perf.ts`. `tooling/ooxml-check/__tests__/perf.test.ts` runs in CI with `pnpm test` and fails when a step goes over its budget.

Measured on 2026-11-22 on an Apple Silicon laptop with Node 26. Each number is one run after a warm-up compile. To measure again, run `node tooling/ooxml-check/perf.ts`.

| Format | Size | File | Compile ms | Read ms | Preview ms |
|---|---|---|---|---|---|
| xlsx | small (20 rows) | 7 KB | 39 | 2 | 5 |
| xlsx | medium (1000 rows) | 29 KB | 108 | 3 | 14 |
| xlsx | large (10000 rows) | 230 KB | 854 | 20 | 347 |
| pptx | small (5 slides) | 30 KB | 17 | 1 | 6 |
| pptx | medium (20 slides) | 72 KB | 35 | 1 | 12 |
| pptx | large (60 slides) | 183 KB | 91 | 3 | 32 |
| docx | small (20 blocks) | 11 KB | 14 | 1 | 3 |
| docx | medium (300 blocks) | 13 KB | 30 | 2 | 14 |
| docx | large (1500 blocks) | 24 KB | 104 | 8 | 52 |

## Budgets

The budgets are about 10 to 50 times the numbers above, so a slower CI runner passes. They catch a step that becomes quadratic, not a 20% change.

| Format | Size | Compile | Read | Preview |
|---|---|---|---|---|
| xlsx | small / medium / large | 2 s / 5 s / 20 s | 0.5 s / 1 s / 3 s | 1 s / 2 s / 8 s |
| pptx | small / medium / large | 3 s / 6 s / 15 s | 0.5 s / 1 s / 2 s | 1 s / 2 s / 5 s |
| docx | small / medium / large | 2 s / 4 s / 10 s | 0.5 s / 1 s / 2 s | 1 s / 2 s / 5 s |

## Not measured

- The LibreOffice steps: workbook recalculation, deck rendering and preview level 2. They depend on the LibreOffice install and take seconds per file.
- Hostile input. `packages/office-read/__tests__/hostile.test.ts` and `packages/office-render/__tests__/hostile.test.ts` give each hostile file a limit of 10 s and 600 MB.

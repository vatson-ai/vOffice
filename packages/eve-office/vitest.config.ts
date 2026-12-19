import { defineConfig } from "vitest/config";
import { workspaceAlias } from "../../vitest.shared";

export default defineConfig({
  resolve: { alias: workspaceAlias },
  test: {
    globals: true,
    // pnpm validate:ooxml --tests: keep every Office file a test writes.
    setupFiles: process.env.OOXML_DUMP_DIR ? ["../../tooling/ooxml-check/vitest-dump.ts"] : [],
    testTimeout: 120_000, hookTimeout: 600_000 },
});

import { defineConfig } from "vitest/config";

export default defineConfig({
  test: {
    include: ["__tests__/**/*.test.ts"],
    setupFiles: process.env.OOXML_DUMP_DIR ? ["./vitest-dump.ts"] : [],
  },
});

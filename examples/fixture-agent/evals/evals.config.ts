import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";

import { defineEvalConfig } from "eve/evals";

import { CAPTURE_DIR_ENV } from "../agent/lib/quality-capture";

export default defineEvalConfig({
  maxConcurrency: 2,
  timeoutMs: 120_000,
  async setup() {
    const dir = await mkdtemp(join(tmpdir(), "office-fixture-quality-"));
    process.env[CAPTURE_DIR_ENV] = dir;
    return dir;
  },
  async teardown(dir) {
    delete process.env[CAPTURE_DIR_ENV];
    if (dir) await rm(dir, { recursive: true, force: true });
  },
});

import { mkdtemp, readFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { describe, expect, it } from "vitest";
import { run } from "../src/tools";

describe("run", () => {
  it.skipIf(process.platform === "win32")("a timeout kills the whole process tree, not only the wrapper script", async () => {
    // Found by tooling/office-open-check.mjs: soffice is often a shell wrapper; the timeout killed the
    // wrapper and left LibreOffice itself running for good, holding memory and its profile.
    const dir = await mkdtemp(join(tmpdir(), "run-test-"));
    const pidFile = join(dir, "pid");
    await expect(run("/bin/sh", ["-c", `sleep 30 & echo $! > ${pidFile}; wait`], 500)).rejects.toThrow(/timed out/);
    const pid = Number(await readFile(pidFile, "utf8"));
    await new Promise((r) => setTimeout(r, 1000));
    expect(() => process.kill(pid, 0)).toThrow();
  });
});

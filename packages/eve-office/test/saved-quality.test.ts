import { createHash } from "node:crypto";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";

import { writeCachedValues } from "@vatsonai/office-compile";
import { EXAMPLE_DECK_SPEC, EXAMPLE_DOCUMENT_SPEC } from "@vatsonai/office-spec";
import { runCreateDeck, runCreateDocument, runCreateWorkbook, runWriteCsv, sandboxHost } from "@vatsonai/office-tools";
import { describe, expect, it } from "vitest";

import { collectCapture, publishCapture, readCapture } from "../../../examples/fixture-agent/agent/lib/quality-capture";
import type { Brief } from "../../../examples/fixture-agent/evals/quality/briefs";
import { gradeSavedFile } from "../../../examples/fixture-agent/evals/quality/saved-file";
import { fakeSandbox } from "./helpers";

describe("saved fixture-agent quality", () => {
  it("grades a captured Word file and fails both corrupt bytes and readable content missing the requested fact", async () => {
    const dir = await mkdtemp(join(tmpdir(), "office-saved-quality-test-"));
    try {
      const sandbox = fakeSandbox();
      const host = sandboxHost(sandbox);
      const output = await runCreateDocument({ filename: "review", spec: EXAMPLE_DOCUMENT_SPEC }, host);
      if (!output.ok) throw new Error("Word fixture did not save");
      const brief: Brief = { id: "review", tool: "office__create_document", prompt: "Write Supplier review 2026.", expect: ["Supplier review 2026"] };
      const stream = await sandbox.readFile({ path: output.file.path });
      if (!stream) throw new Error("Word fixture was missing");
      const disk = await collectCapture(stream);
      await publishCapture(dir, "session", "call", disk);
      expect(await readCapture(dir, "other-session", "call", 0)).toBeNull();
      const saved = await readCapture(dir, "session", "call", 0);
      expect(await gradeSavedFile(brief, output, saved)).toEqual({
        items: [],
        sha256: createHash("sha256").update(disk).digest("hex"),
        size: disk.length,
      });
      expect((await gradeSavedFile(brief, output, disk.subarray(0, -40))).items).toEqual([expect.stringContaining("could not be read")]);
      expect((await gradeSavedFile(brief, output, null)).items).toEqual([expect.stringContaining("No bytes")]);

      const replacement = await runCreateDocument(
        { filename: "review", spec: { ...EXAMPLE_DOCUMENT_SPEC, title: "Supplier review 2025" } },
        host,
      );
      if (!replacement.ok) throw new Error("Replacement Word fixture did not save");
      const changed = sandbox.files.get(output.file.path)!;
      expect((await gradeSavedFile(brief, output, changed)).items).toEqual(["missing Supplier review 2026"]);
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });

  it("checks the saved numeric formula cache even when the input formula is correct", async () => {
    const sandbox = fakeSandbox();
    const output = await runCreateWorkbook({
      filename: "costs",
      spec: {
        sheets: [{
          name: "Costs",
          cells: [
            { ref: "A1", value: "Budget" },
            { ref: "B1", value: 42000 },
            { ref: "A2", value: "Actual" },
            { ref: "B2", value: 43500 },
            { ref: "A3", value: "Variance" },
            { ref: "B3", formula: "=B2-B1" },
          ],
        }],
      },
    }, sandboxHost(sandbox));
    if (!output.ok) throw new Error("Workbook fixture did not save");
    const bytes = sandbox.files.get(output.file.path)!;
    const brief: Brief = {
      id: "costs",
      tool: "office__create_workbook",
      prompt: "Compare actual 43,500 EUR against budget 42,000 EUR and show the variance.",
      expect: ["42000", "43500"],
      results: [{ label: "variance", values: [1500], tolerance: 0.01 }],
    };
    expect((await gradeSavedFile(brief, output, bytes)).items).toEqual([]);
    const stale = await writeCachedValues(bytes, new Map([["Costs", new Map([["B3", { t: "n", v: "0" }]])]]));
    expect(stale.filled).toBe(1);
    expect((await gradeSavedFile(brief, output, stale.bytes)).items).toEqual(["no saved formula cache matches variance (1500)"]);
  });

  it("reads a saved deck and rejects CSV bytes substituted at its path", async () => {
    const sandbox = fakeSandbox();
    const host = sandboxHost(sandbox);
    const deck = await runCreateDeck({ filename: "slides", spec: EXAMPLE_DECK_SPEC }, host);
    const csv = await runWriteCsv({ filename: "invoices", header: ["Invoice", "Amount"], rows: [["INV-2041", 2480]] }, host);
    if (!deck.ok || !csv.ok) throw new Error("Deck or CSV fixture did not save");
    const deckBrief: Brief = { id: "slides", tool: "office__create_deck", prompt: "Summarize the quarter.", expect: ["Quarterly business review"] };
    const csvBrief: Brief = { id: "invoices", tool: "office__write_csv", prompt: "Export INV-2041 for 2480.", expect: ["INV-2041", "2480"] };
    const csvBytes = sandbox.files.get(csv.file.path)!;
    expect((await gradeSavedFile(deckBrief, deck, sandbox.files.get(deck.file.path)!)).items).toEqual([]);
    expect((await gradeSavedFile(csvBrief, csv, csvBytes)).items).toEqual([]);
    expect((await gradeSavedFile(deckBrief, deck, csvBytes)).items).toEqual(["Expected slides.pptx, read csv."]);
  });
});

import { describe, expect, it } from "vitest";
import { type DocumentSpecInput, EXAMPLE_DOCUMENT_SPEC, inlineText, parseDocumentSpec } from "../src";

const doc = (blocks: DocumentSpecInput["blocks"], extra: Partial<DocumentSpecInput> = {}): DocumentSpecInput => ({ title: "Report", blocks, ...extra });

function warnings(input: DocumentSpecInput) {
  const r = parseDocumentSpec(input);
  if (!r.ok) throw new Error(JSON.stringify(r.issues));
  return r.warnings;
}

describe("DocumentSpec", () => {
  it("parses the reference spec with no warnings", () => {
    const r = parseDocumentSpec(EXAMPLE_DOCUMENT_SPEC);
    expect(r.ok).toBe(true);
    if (r.ok) expect(r.warnings).toEqual([]);
  });

  it("defaults to en-US, portrait and Letter; A4 for other locales", () => {
    const us = parseDocumentSpec(doc([{ kind: "paragraph", text: "Hi" }]));
    expect(us.ok && us.spec).toMatchObject({ lang: "en-US", page: { size: "Letter", orientation: "portrait" } });
    const de = parseDocumentSpec(doc([{ kind: "paragraph", text: "Hallo" }], { lang: "de-DE" }));
    expect(de.ok && de.spec.page.size).toBe("A4");
    const set = parseDocumentSpec(doc([{ kind: "paragraph", text: "Hi" }], { page: { size: "A4", orientation: "landscape" } }));
    expect(set.ok && set.spec.page).toEqual({ size: "A4", orientation: "landscape" });
  });

  it("rejects unknown fields, heading level 4 and nesting deeper than two levels", () => {
    expect(parseDocumentSpec({ ...doc([{ kind: "paragraph", text: "x" }]), colour: "red" }).ok).toBe(false);
    expect(parseDocumentSpec(doc([{ kind: "heading", level: 4 as 1, text: "x" }])).ok).toBe(false);
    expect(parseDocumentSpec(doc([{ kind: "list", items: [{ text: "x", level: 2 }] }])).ok).toBe(false);
  });

  it("accepts partial design and page overrides and rejects out-of-range values", () => {
    const input = doc([{ kind: "paragraph", text: "Body" }], {
      page: { marginsPt: { bottom: 60 } },
      design: { bodySizePt: 11.5, headingAfterPt: 0, titleRule: false },
    });
    const result = parseDocumentSpec(input);
    expect(result.ok && result.spec).toMatchObject({
      page: { size: "Letter", orientation: "portrait", marginsPt: { bottom: 60 } },
      design: input.design,
    });
    expect(parseDocumentSpec({ ...input, page: { marginsPt: { bottom: 20 } } }).ok).toBe(false);
    expect(parseDocumentSpec({ ...input, design: { titleSizePt: 80 } }).ok).toBe(false);
    expect(parseDocumentSpec({ ...input, design: { headingBeforePt: -1 } }).ok).toBe(false);
    expect(parseDocumentSpec({ ...input, design: { lineHeight: 0.9 } }).ok).toBe(false);
  });

  it("rejects ragged tables as a P2 error", () => {
    const r = parseDocumentSpec(doc([{ kind: "table", columns: ["A", "B"], rows: [["1"]] }]));
    expect(r.ok).toBe(false);
    if (!r.ok) expect(r.issues[0]).toMatchObject({ path: "blocks[0].rows[0]", severity: "error", rule: "P2" });
  });

  it("warns on skipped heading levels and typed numbering (P1)", () => {
    const w = warnings(
      doc([
        { kind: "heading", level: 1, text: "One" },
        { kind: "heading", level: 3, text: "Three" },
        { kind: "paragraph", text: "1. First step" },
        { kind: "list", items: ["a) typed", { text: "orphan", level: 1 }] },
      ]),
    );
    expect(w.map((i) => [i.rule, i.path])).toEqual([
      ["P1", "blocks[1].level"],
      ["P1", "blocks[2].text"],
      ["P1", "blocks[3].items[0]"],
    ]);
    const nested = warnings(doc([{ kind: "list", items: [{ text: "orphan", level: 1 }] }]));
    expect(nested[0]).toMatchObject({ rule: "P1", path: "blocks[0].items[0]" });
  });

  it("warns on empty pages, lone headings and wide tables (P2)", () => {
    const w = warnings(
      doc([
        { kind: "paragraph", text: "Intro" },
        { kind: "pageBreak" },
        { kind: "pageBreak" },
        { kind: "heading", level: 1, text: "Alone" },
        { kind: "pageBreak" },
        { kind: "table", columns: ["1", "2", "3", "4", "5", "6", "7", "8"], rows: [[1, 2, 3, 4, 5, 6, 7, 8]] },
        { kind: "pageBreak" },
      ]),
    );
    expect(w.every((i) => i.rule === "P2")).toBe(true);
    expect(w.map((i) => i.path)).toEqual(["blocks[2]", "blocks[3]", "blocks[5].columns", "blocks[6]"]);
    const wide = warnings(
      doc([{ kind: "table", columns: ["1", "2", "3", "4", "5", "6", "7", "8"], rows: [[1, 2, 3, 4, 5, 6, 7, 8]] }], {
        page: { orientation: "landscape" },
      }),
    );
    expect(wide).toEqual([]);
  });

  it("warns on placeholder text (P3)", () => {
    const w = warnings(doc([{ kind: "paragraph", text: ["Signed by ", { text: "[Insert name]", bold: true }] }, { kind: "list", items: ["TBD"] }]));
    expect(w.map((i) => [i.rule, i.path])).toEqual([
      ["P3", "blocks[0].text"],
      ["P3", "blocks[1].items[0]"],
    ]);
  });

  it("joins runs into plain text", () => {
    expect(inlineText(["a ", { text: "b", bold: true }, " c"])).toBe("a b c");
  });
});

describe("DocumentSpec as a tool schema", () => {
  it("converts to compact JSON Schema through the AI SDK", async () => {
    const { zodSchema } = await import("ai");
    const { DocumentSpecSchema } = await import("../src");
    const json = (await zodSchema(DocumentSpecSchema).jsonSchema) as { properties: Record<string, unknown> };
    expect(Object.keys(json.properties)).toEqual(expect.arrayContaining(["blocks", "page", "lang", "font"]));
    expect(JSON.stringify(json).length).toBeLessThan(20_000);
  });
});

describe("DocumentSpec business parts", () => {
  it("judges table width by the orientation of the section the table is in", () => {
    const wide = { kind: "table" as const, columns: ["A", "B", "C", "D", "E", "F", "G", "H"], rows: [["1", "2", "3", "4", "5", "6", "7", "8"]] };
    expect(warnings(doc([wide])).map((w) => w.path)).toContain("blocks[0].columns");
    expect(warnings(doc([{ kind: "paragraph", text: "x" }, { kind: "section", orientation: "landscape" }, wide])).map((w) => w.path)).not.toContain("blocks[2].columns");
  });

  it("allows a third level only in clauses and warns on contents without headings", () => {
    expect(parseDocumentSpec(doc([{ kind: "list", style: "clauses", items: ["a", { text: "b", level: 1 }, { text: "c", level: 2 }] }])).ok).toBe(true);
    expect(warnings(doc([{ kind: "toc" }, { kind: "paragraph", text: "x" }]))).toContainEqual(expect.objectContaining({ path: "blocks[0]", rule: "P1" }));
  });

  it("keeps every earlier spec valid: the new parts are optional", () => {
    const r = parseDocumentSpec(EXAMPLE_DOCUMENT_SPEC);
    expect(r.ok && r.spec).not.toHaveProperty("comments");
    expect(r.ok && r.spec).not.toHaveProperty("trackChanges");
  });

  it("a comment anchor with no comment says how to add one", () => {
    const r = parseDocumentSpec({ title: "Letter", blocks: [{ kind: "paragraph", text: "Ref 12", comment: "refline" }] });
    const text = (r.ok ? r.warnings : r.issues).map((i) => i.message).join("\n");
    expect(text).toContain('No comment with id "refline" in comments (none defined). Add { "id": "refline", "author": "...", "text": "..." } to the top-level comments, or drop the comment field');
  });
});

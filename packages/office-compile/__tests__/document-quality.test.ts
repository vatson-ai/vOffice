import { validatePackage } from "@vatsonai/office-render";
import type { DocumentSpecInput } from "@vatsonai/office-spec";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { buildDocument, isClauseHeading, percentWidths } from "../src";

async function build(input: DocumentSpecInput) {
  const r = await buildDocument(input);
  if (!r.ok) throw new Error(r.feedback);
  expect((await validatePackage(r.bytes, "docx")).issues).toEqual([]);
  const zip = await JSZip.loadAsync(r.bytes);
  const read = async (p: string) => (await zip.file(p)?.async("string")) ?? "";
  return { r, doc: await read("word/document.xml"), settings: await read("word/settings.xml"), rels: await read("word/_rels/document.xml.rels"), styles: await read("word/styles.xml"), footer: await read("word/footer1.xml") };
}

describe("document design", () => {
  const input: DocumentSpecInput = {
    title: "Test report",
    subtitle: "April review",
    footer: "Operations",
    blocks: [
      { kind: "heading", level: 1, text: "Summary" },
      { kind: "paragraph", text: "The findings follow." },
      { kind: "section", orientation: "landscape" },
      { kind: "table", columns: ["Item", "Cost"], rows: [["A", 52]] },
    ],
  };

  it("writes editable styles and uses physical margins for landscape tables and footer tabs", async () => {
    const { doc, styles, footer } = await build({
      ...input,
      page: { marginsPt: { top: 54, left: 90, right: 60 } },
      design: {
        bodySizePt: 11.2, titleSizePt: 30, heading1SizePt: 19, heading2SizePt: 15.5, heading3SizePt: 12,
        lineHeight: 1.15, paragraphAfterPt: 7, headingBeforePt: 16, headingAfterPt: 0,
        titleAlignment: "center", titleRule: false,
      },
    });
    expect(styles).toMatch(/<w:docDefaults>[\s\S]*?<w:sz w:val="22"\/>[\s\S]*?<w:spacing[^>]*w:after="140"[^>]*w:line="276"/);
    expect(styles).toMatch(/w:styleId="Title"(?:(?!<\/w:style>)[\s\S])*<w:jc w:val="center"\/(?:(?!<\/w:style>)[\s\S])*w:sz w:val="60"/);
    for (const [level, size] of [[1, 38], [2, 31], [3, 24]]) {
      const style = styles.split(`w:styleId="Heading${level}"`)[1]?.split("</w:style>")[0];
      expect(style).toContain("<w:keepNext/>");
      expect(style).toMatch(/<w:spacing w:after="0" w:before="320"/);
      expect(style).toContain(`<w:sz w:val="${size}"/>`);
    }
    expect(doc).toContain('<w:pStyle w:val="Heading1"/>');
    expect(doc).toMatch(/<w:jc w:val="center"\/>(?:(?!<\/w:p>)[\s\S])*April review/);
    expect(doc).not.toContain("<w:pBdr>");
    expect(doc.match(/<w:pgMar\b[^>]+\/>/g)).toHaveLength(2);
    expect(doc.match(/<w:pgMar\b[^>]*w:top="1080"[^>]*w:right="1200"[^>]*w:bottom="1440"[^>]*w:left="1800"/g)).toHaveLength(2);
    expect(doc).toContain('<w:tblW w:type="dxa" w:w="12840"/>');
    expect(footer).toContain('w:pos="9240"');
  });

  it("preserves document content and defaults when optional controls are empty", async () => {
    const defaults = await build(input);
    const empty = await build({ ...input, page: { marginsPt: {} }, design: {} });
    expect(empty.doc).toEqual(defaults.doc);
    expect(empty.styles).toEqual(defaults.styles);
    expect(empty.footer).toEqual(defaults.footer);
    expect(defaults.doc).toContain("<w:pBdr>");
  });
});

describe("letters and memos", () => {
  it("writes line breaks, no title with titleStyle none, links and underlines", async () => {
    const { doc, rels } = await build({
      title: "Letter to Harbor Supplies",
      titleStyle: "none",
      blocks: [
        { kind: "paragraph", text: "Brightline Studio\n14 Mill Lane\nPortland" },
        { kind: "paragraph", text: ["Terms are at ", { text: "our site", link: "https://brightline.example/terms" }, ", ", { text: "binding", underline: true }, "."] },
      ],
    });
    expect(doc).not.toContain('w:val="Title"');
    expect(doc).not.toContain("Letter to Harbor Supplies");
    expect((doc.match(/<w:br\/>/g) ?? []).length).toBe(2);
    expect(doc).toContain("<w:hyperlink");
    expect(rels).toContain('Target="https://brightline.example/terms"');
    expect(doc).toMatch(/<w:u w:val="single"\/>/);
  });

  it("makes a layout table with no header row and no rules, at the given widths", async () => {
    const { doc } = await build({
      title: "Memo",
      titleStyle: "none",
      blocks: [{ kind: "table", header: false, widths: [25, 75], columns: ["To", "All staff"], rows: [["From", "Finance"]] }],
    });
    expect(doc).not.toContain("<w:tblHeader");
    expect(doc).not.toMatch(/w:fill="[0-9A-F]{6}"/);
    const grid = [...doc.matchAll(/<w:gridCol w:w="(\d+)"\/>/g)].map((m) => Number(m[1]));
    expect(grid[1]! / grid[0]!).toBeCloseTo(3, 1);
    expect(percentWidths([1, 3], 1000)).toEqual([250, 750]);
  });
});

describe("cover page", () => {
  it("puts the title on its own page with no header or footer", async () => {
    const { doc } = await build({
      title: "Services agreement",
      titleStyle: "cover",
      subtitle: "Draft",
      footer: "Draft",
      blocks: [{ kind: "heading", level: 1, text: "Parties" }, { kind: "paragraph", text: "The parties are named here." }],
    });
    expect(doc).toContain('<w:br w:type="page"/>');
    expect(doc).toContain("<w:titlePg/>");
    expect(doc.indexOf("Services agreement")).toBeLessThan(doc.indexOf('<w:br w:type="page"/>'));
    expect(doc.indexOf('<w:br w:type="page"/>')).toBeLessThan(doc.indexOf("Parties"));
  });
});

describe("contents", () => {
  it("does not make Word ask to update fields on open", async () => {
    const { settings } = await build({ title: "Report", blocks: [{ kind: "toc" }, { kind: "heading", level: 1, text: "One" }, { kind: "paragraph", text: "Text." }] });
    expect(settings).not.toContain("updateFields");
  });
});

describe("clause headings", () => {
  it("are bold and kept with their first sub-clause", async () => {
    const items = ["Payment", { text: "The customer pays within 30 days.", level: 1 }, "This clause is a whole sentence on its own.", { text: "A sub-clause.", level: 1 }];
    expect(isClauseHeading(items, 0)).toBe(true);
    expect(isClauseHeading(items, 1)).toBe(false);
    expect(isClauseHeading(items, 2)).toBe(false);
    const { doc } = await build({ title: "Agreement", blocks: [{ kind: "list", style: "clauses", items }] });
    const para = /<w:p>(?:(?!<\/w:p>)[\s\S])*Payment(?:(?!<\/w:p>)[\s\S])*<\/w:p>/.exec(doc)?.[0] ?? "";
    expect(para).toContain("<w:keepNext/>");
    expect(para).toContain("<w:b/>");
  });
});

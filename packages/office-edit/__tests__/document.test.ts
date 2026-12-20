import { buildDocument } from "@vatsonai/office-compile";
import { readText } from "@vatsonai/office-read";
import { validatePackage } from "@vatsonai/office-render";
import { EXAMPLE_DOCUMENT_SPEC } from "@vatsonai/office-spec";
import { comparePackages, documentPageBreakCandidates, editDocument, outlineDocument, type DocumentEditPlanInput, type EditResult, type EditSuccess } from "../src/index";
import { OfficePackage } from "../src/package";
import { fieldDocument, handDocument, reviewedDocument } from "./fixtures";

function ok(r: EditResult): EditSuccess & { bytes: Uint8Array } {
  if (!r.ok) throw new Error(`${r.error} | candidates: ${r.candidates.join("; ")}`);
  return r as EditSuccess & { bytes: Uint8Array };
}

const same = (a: Uint8Array, b: Uint8Array) => Buffer.compare(a, b) === 0;
const doc = (bytes: Uint8Array) => new OfficePackage(bytes).need("word/document.xml");
const text = async (bytes: Uint8Array) => (await readText(bytes, { kind: "docx" })).text;

describe("editDocument on a hand-written document", () => {
  const src = handDocument();

  it("replaces text split across runs and keeps each run's formatting", async () => {
    const r = ok(await editDocument(src, { ops: [{ op: "replace_text", find: "monthly report", replace: "weekly summary" }] }));
    const xml = doc(r.bytes);
    // The new text sits in the run where the match started (plain); the italic run lost its part.
    expect(xml).toContain('<w:r><w:t xml:space="preserve">Acme sends a weekly summary</w:t></w:r>');
    expect(xml).not.toContain("thly re");
    expect(xml).toContain('<w:t xml:space="preserve"> by the 5th day.</w:t>');
    expect(xml).toContain('<w:bookmarkStart w:id="0" w:name="scope"/>');
    expect(await text(r.bytes)).toContain("Acme sends a weekly summary by the 5th day.");
    const cmp = comparePackages(src, r.bytes);
    expect(cmp.changed).toEqual(["word/document.xml"]);
    expect(cmp.recompressed).toEqual([]);
    expect((await validatePackage(r.bytes, "docx")).issues).toEqual([]);
  });

  it("fills placeholders cut across runs, in the body, a table and the header", async () => {
    const r = ok(await editDocument(src, { ops: [{ op: "fill_placeholders", values: { "Client name": "Bolt Kft.", "Monthly fee": "EUR 1,200", "Start date": "1 January", Company: "Acme" } }] }));
    const t = await text(r.bytes);
    expect(t).toContain("This agreement is between Bolt Kft. and Acme Ltd.");
    expect(t).toContain("The fee is EUR 1,200 per month.");
    expect(t).toContain("Start | 1 January");
    expect(new OfficePackage(r.bytes).need("word/header1.xml")).toContain("Acme confidential");
    // The filled name keeps the bold of the run it started in.
    expect(doc(r.bytes)).toContain('<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">Bolt Kft.</w:t></w:r>');
    expect(r.changes[0]).toContain("Client name (1x)");
  });

  it("records edits as tracked changes", async () => {
    const r = ok(
      await editDocument(src, {
        track: { author: "Legal team", date: "2026-11-22T10:00:00Z" },
        ops: [
          { op: "replace_text", find: "30 days", replace: "14 days" },
          { op: "insert_blocks", anchor: { heading: "Late payment" }, position: "section_end", blocks: [{ kind: "paragraph", text: "Interest is 8% a year." }] },
          { op: "delete_section", heading: "Term" },
        ],
      }),
    );
    const xml = doc(r.bytes);
    // Only the word that changes is marked; " days" stays as it was.
    expect(xml).toMatch(/<w:del w:id="\d+" w:author="Legal team" w:date="2026-11-22T10:00:00Z"><w:r><w:delText xml:space="preserve">30<\/w:delText><\/w:r><\/w:del><w:ins w:id="\d+" w:author="Legal team" w:date="2026-11-22T10:00:00Z"><w:r><w:t xml:space="preserve">14<\/w:t><\/w:r><\/w:ins><w:r><w:t xml:space="preserve"> days/);
    expect(xml).toContain("Interest is 8% a year.");
    expect(xml).toMatch(/<w:pPr><w:rPr><w:ins w:id="\d+" w:author="Legal team"/);
    // The deleted section stays in the file, marked deleted, table rows too.
    expect(xml).toContain('<w:delText xml:space="preserve">Term</w:delText>');
    expect(xml).toMatch(/<w:trPr><w:del /);
    const ids = [...xml.matchAll(/<w:(?:ins|del) w:id="(\d+)"/g)].map((m) => m[1]);
    expect(new Set(ids).size).toBe(ids.length);
    expect((await validatePackage(r.bytes, "docx")).issues).toEqual([]);
  });

  it("inserts DocumentSpec blocks in the document's own styles", async () => {
    const r = ok(
      await editDocument(src, {
        ops: [
          {
            op: "insert_blocks",
            anchor: { heading: "Fees" },
            position: "section_end",
            blocks: [
              { kind: "heading", level: 2, text: "Discounts" },
              { kind: "paragraph", text: [{ text: "Early payment ", bold: true }, "earns 2%."] },
              { kind: "list", style: "number", items: ["Pay within 10 days", "Quote the invoice number"] },
              { kind: "list", style: "bullet", items: ["Bank transfer only"] },
              { kind: "table", columns: ["Paid within", "Discount"], rows: [["10 days", 0.02], ["20 days", 0.01]] },
            ],
          },
        ],
      }),
    );
    const xml = doc(r.bytes);
    expect(xml).toContain('<w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t xml:space="preserve">Discounts</w:t>');
    expect(xml).toContain('<w:tblStyle w:val="TableGrid"/>');
    const numbering = new OfficePackage(r.bytes).need("word/numbering.xml");
    // A numbered list restarts at 1 on the document's decimal list; bullets get a new abstract list.
    expect(numbering).toContain('<w:num w:numId="2"><w:abstractNumId w:val="0"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride></w:num>');
    expect(numbering).toMatch(/<w:abstractNum w:abstractNumId="1">[\s\S]*w:val="bullet"/);
    expect(numbering.indexOf("<w:abstractNum w:abstractNumId=\"1\"")).toBeLessThan(numbering.indexOf("<w:num "));
    const t = await text(r.bytes);
    expect(t.indexOf("Discounts")).toBeGreaterThan(t.indexOf("Late invoices carry interest."));
    expect(t.indexOf("Discounts")).toBeLessThan(t.indexOf("Term"));
    expect((await validatePackage(r.bytes, "docx")).issues).toEqual([]);
  });

  it("an item inserted next to a numbered list continues it instead of starting at 1", async () => {
    const r = ok(await editDocument(src, { ops: [{ op: "insert_blocks", anchor: { text: "Second item" }, position: "after", blocks: [{ kind: "list", style: "number", items: ["Third item"] }] }] }));
    const xml = doc(r.bytes);
    expect(xml).toMatch(/<w:pStyle w:val="ListParagraph"\/><w:numPr><w:ilvl w:val="0"\/><w:numId w:val="1"\/><\/w:numPr><\/w:pPr><w:r><w:t xml:space="preserve">Third item/);
    // No new list was made.
    expect(new OfficePackage(r.bytes).need("word/numbering.xml")).not.toContain('w:numId="2"');
    // Inserted before the first item, it takes the list's numbering too; restart: true starts a new list.
    const before = ok(await editDocument(src, { ops: [{ op: "insert_blocks", anchor: { text: "First item" }, position: "before", blocks: [{ kind: "list", style: "number", items: ["Zeroth item"] }] }] }));
    expect(doc(before.bytes)).toMatch(/<w:numId w:val="1"\/><\/w:numPr><\/w:pPr><w:r><w:t xml:space="preserve">Zeroth item/);
    // A bullet list next to a numbered one is its own list.
    const bullets = ok(await editDocument(src, { ops: [{ op: "insert_blocks", anchor: { text: "Second item" }, position: "after", blocks: [{ kind: "list", style: "bullet", items: ["Aside"] }] }] }));
    expect(doc(bullets.bytes)).not.toMatch(/<w:numId w:val="1"\/><\/w:numPr><\/w:pPr><w:r><w:t xml:space="preserve">Aside/);
  });

  it("replacing text across bold and plain runs keeps each kept character's formatting", async () => {
    const pkg = new OfficePackage(src);
    pkg.write("word/document.xml", pkg.need("word/document.xml").replace('<w:r><w:t xml:space="preserve">Invoices are due in 30 days.</w:t></w:r>', '<w:r><w:t xml:space="preserve">Open at </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">8:00</w:t></w:r><w:r><w:t xml:space="preserve"> am.</w:t></w:r>'));
    const r = ok(await editDocument(pkg.save().bytes, { ops: [{ op: "replace_text", find: "8:00 am", replace: "5:00 am" }] }));
    const xml = doc(r.bytes);
    expect(xml).toContain('<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">5:00</w:t></w:r><w:r><w:t xml:space="preserve"> am.</w:t></w:r>');
  });

  it("a tracked paragraph rewrite marks only the words that change", async () => {
    const r = ok(
      await editDocument(src, {
        track: { author: "Legal team", date: "2026-11-22T10:00:00Z" },
        ops: [{ op: "replace_paragraph", anchor: { text: "Invoices are due" }, text: "Invoices are due in 14 calendar days." }],
      }),
    );
    const xml = doc(r.bytes);
    expect(xml).toContain('<w:t xml:space="preserve">Invoices are due in </w:t>');
    expect(xml).toMatch(/<w:delText xml:space="preserve">30<\/w:delText>/);
    expect(xml).toMatch(/<w:ins [^>]*><w:r><w:t xml:space="preserve">14 calendar<\/w:t><\/w:r><\/w:ins>/);
    expect(xml).not.toContain('<w:delText xml:space="preserve">Invoices');
    expect(r.changes[0]).toContain("word by word");
    // A rewrite that keeps little of the old text is one replacement.
    const all = ok(await editDocument(src, { track: { author: "Legal team" }, ops: [{ op: "replace_paragraph", anchor: { text: "Invoices are due" }, text: "Payment terms follow the master agreement." }] }));
    expect(doc(all.bytes)).toContain('<w:delText xml:space="preserve">Invoices are due in 30 days.</w:delText>');
    expect((await validatePackage(r.bytes, "docx")).issues).toEqual([]);
  });

  it("add_table_row copies the look of the row it follows", async () => {
    const r = ok(await editDocument(src, { ops: [{ op: "add_table_row", after: "Start", values: ["End", "{{End date}}"] }] }));
    const xml = doc(r.bytes);
    expect(xml).toMatch(/<w:tr><w:tc><w:p><w:r><w:t xml:space="preserve">Start<\/w:t><\/w:r><\/w:p><\/w:tc><w:tc><w:p><w:r><w:t xml:space="preserve">\{\{Start date\}\}<\/w:t><\/w:r><\/w:p><\/w:tc><\/w:tr><w:tr><w:tc><w:p><w:r><w:t xml:space="preserve">End<\/w:t>/);
    expect(await text(r.bytes)).toContain("End");
    const tracked = ok(await editDocument(src, { track: { author: "Legal team" }, ops: [{ op: "add_table_row", after: "start", values: ["End"] }] }));
    expect(doc(tracked.bytes)).toMatch(/<w:tr><w:trPr><w:ins w:id="\d+" w:author="Legal team"/);
    const missing = await editDocument(src, { ops: [{ op: "add_table_row", after: "Stat", values: ["x"] }] });
    expect(missing).toMatchObject({ ok: false, candidates: expect.arrayContaining(["Start"]) });
    expect((await validatePackage(tracked.bytes, "docx")).issues).toEqual([]);
  });

  it("add_comment anchors a comment on text that spans runs", async () => {
    const r = ok(await editDocument(src, { ops: [{ op: "add_comment", on: "monthly report", text: "Which day exactly?", author: "Ana Ruiz" }] }));
    const pkg = new OfficePackage(r.bytes);
    const xml = pkg.need("word/document.xml");
    expect(xml).toMatch(/<w:commentRangeStart w:id="0"\/><w:r><w:t xml:space="preserve">Acme sends a mon/);
    expect(xml).toContain('<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>');
    const comments = pkg.need("word/comments.xml");
    expect(comments).toMatch(/<w:comment w:id="0" w:author="Ana Ruiz" w:date="[^"]+" w:initials="AR"><w:p><w:r><w:t xml:space="preserve">Which day exactly\?<\/w:t>/);
    expect(pkg.need("[Content_Types].xml")).toContain("/word/comments.xml");
    expect((await validatePackage(r.bytes, "docx")).issues).toEqual([]);
    const none = await editDocument(src, { ops: [{ op: "add_comment", on: "no such words", text: "x", author: "A" }] });
    expect(none).toMatchObject({ ok: false, error: expect.stringContaining("No paragraph contains") });
  });

  it("deletes a section and its subsections", async () => {
    const r = ok(await editDocument(src, { ops: [{ op: "delete_section", heading: "fees" }] }));
    const t = await text(r.bytes);
    expect(t).not.toContain("Payment terms");
    expect(t).not.toContain("Late invoices");
    expect(t).toContain("Term");
    expect(outlineDocument(r.bytes).join("\n")).not.toContain("Fees");
  });

  it("replaces a paragraph keeping its first run's formatting", async () => {
    const r = ok(await editDocument(src, { ops: [{ op: "replace_paragraph", anchor: { text: "Invoices are due" }, text: "Invoices are due in 14 days." }] }));
    expect(await text(r.bytes)).toContain("Invoices are due in 14 days.");
  });

  it("names a missing anchor with candidates", async () => {
    const r = await editDocument(src, { ops: [{ op: "delete_section", heading: "Payment term" }, { op: "insert_blocks", anchor: { heading: "Feez" }, blocks: [{ kind: "pageBreak" }] }] });
    expect(r.ok).toBe(false);
    if (r.ok) return;
    expect(r.op).toBe(2);
    expect(r.error).toContain('No heading "Feez"');
    expect(r.candidates).toContain("Fees");
  });

  it("outlines headings with paragraph numbers", () => {
    const o = outlineDocument(src);
    expect(o[0]).toBe("Title (paragraph 1): Service agreement");
    expect(o).toContain("  H2 (paragraph 7): Payment terms");
  });
});

describe("editDocument on a reviewed document with merged cells", () => {
  const src = reviewedDocument();
  const track = { author: "Smith & Co", date: "2026-12-01T09:00:00Z" };
  const rows = (xml: string) => xml.match(/<w:tr[ >].*?<\/w:tr>/gs) ?? [];
  /** Each row as its cell texts; a cell that continues the merge above it reads "^". */
  const grid = (bytes: Uint8Array) =>
    rows(doc(bytes)).map((tr) =>
      (tr.match(/<w:tc>.*?<\/w:tc>/gs) ?? []).map((tc) => (/<w:vMerge\/>/.test(tc) ? "^" : [...tc.matchAll(/<w:t [^>]*>([^<]*)/g)].map((m) => m[1]).join(""))).join(" | "),
    );
  const before = grid(src);
  const addRow = async (after: string, values: (string | number | null)[], tracked = false) => ok(await editDocument(src, { ops: [{ op: "add_table_row", after, values }], ...(tracked ? { track } : {}) }));

  it("marks deleted paragraphs and rows where the file format allows it", async () => {
    const r = ok(await editDocument(src, { track, ops: [{ op: "delete_section", heading: "1. Fees" }, { op: "delete_section", heading: "2. Regions" }] }));
    const xml = doc(r.bytes);
    const marks = [...xml.matchAll(/<w:pPr>(?:<w:pStyle [^>]*>)?<w:rPr>(.*?)<\/w:rPr>/g)].map((m) => m[1]!.replace(/<w:(\w+)[^>]*>/g, "$1 ").trim());
    expect(new Set(marks)).toEqual(new Set(["del b", "ins del b", "del"]));
    expect(rows(xml).map((tr) => /<w:trPr>(.*?)<\/w:trPr>/.exec(tr)![1]!.replace(/<w:(\w+)[^>]*>/g, "$1 ").trim())).toEqual(["cantSplit tblHeader del", ...Array(4).fill("cantSplit del"), "cantSplit ins del"]);
    expect(new Set([...xml.matchAll(/w:author="([^"]*)"/g)].map((m) => m[1]))).toEqual(new Set(["Ana Ruiz", "Smith &amp; Co"]));
    // A paragraph and a table that are already marked as deleted get no second mark.
    const again = ok(await editDocument(r.bytes, { track, ops: [{ op: "delete_paragraph", anchor: { index: 1 } }] }));
    expect(same(again.bytes, r.bytes)).toBe(true);
  });

  it("a row added after a merged label goes under all its rows and takes none of them", async () => {
    expect((await addRow("North", ["South", "January", "Ola"])).changes[0]).toContain("under the 3 merged rows");
    for (const tracked of [false, true]) {
      const r = await addRow("North", ["South", "January", "Ola"], tracked);
      expect(grid(r.bytes)).toEqual([...before.slice(0, 4), "South | January | Ola", ...before.slice(4)]);
      expect(doc(r.bytes).match(/<w:vMerge/g)).toHaveLength(5);
    }
  });

  it("a null under a merged label adds the row to that label", async () => {
    const r = await addRow("North", [null, "April", "Ola"]);
    expect(grid(r.bytes)).toEqual([...before.slice(0, 4), "^ | April | Ola", ...before.slice(4)]);
  });

  it("a row added inside another column's merge keeps that merge whole", async () => {
    const r = await addRow("East", ["South", "January"]);
    expect(grid(r.bytes)).toEqual([...before.slice(0, 5), "South | January | ^", before[5]]);
    const lost = await editDocument(src, { ops: [{ op: "add_table_row", after: "East", values: ["South", "January", "Ola"] }] });
    expect(lost).toMatchObject({ ok: false, error: expect.stringContaining("Cell 3") });
  });

  it("joins a merge of another column that starts lower in the group", async () => {
    const pkg = new OfficePackage(src);
    const cell = (t: string) => `<w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:t xml:space="preserve">${t}</w:t>`;
    const merged = (t: string, m: string) => cell(t).replace("</w:tcPr>", `${m}</w:tcPr>`);
    pkg.write("word/document.xml", pkg.need("word/document.xml").replace(cell("Max"), merged("Max", '<w:vMerge w:val="restart"/>')).replace('<w:vMerge w:val="restart"/></w:tcPr><w:p><w:pPr><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:t xml:space="preserve">Noa', '<w:vMerge/></w:tcPr><w:p><w:pPr><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:t xml:space="preserve">Noa'));
    const bytes = pkg.save().bytes;
    expect(grid(bytes).slice(3)).toEqual(["^ | March | Max", "East | January | ^", "West | January | ^"]);
    const r = ok(await editDocument(bytes, { ops: [{ op: "add_table_row", after: "North", values: ["South", "January"] }] }));
    expect(grid(r.bytes).slice(3)).toEqual(["^ | March | Max", "South | January | ^", "East | January | ^", "West | January | ^"]);
  });

  it("a copied row takes no tracked change from the row it follows", async () => {
    const trPr = (bytes: Uint8Array) => /<w:trPr>(.*?)<\/w:trPr>/.exec(rows(doc(bytes)).at(-1)!)![1]!;
    expect(trPr((await addRow("West", ["South", "January", "Ola"])).bytes)).toBe("<w:cantSplit/>");
    const r = await addRow("West", ["South", "January", "Ola"], true);
    expect(trPr(r.bytes)).toMatch(/^<w:cantSplit\/><w:ins w:id="\d+" w:author="Smith &amp; Co" w:date="[^"]*"\/>$/);
    expect(rows(doc(r.bytes)).at(-1)).toMatch(/<w:rPr><w:ins [^>]*\/><w:b\/><\/w:rPr>/);
    // A row under the header is not a second header.
    expect(doc((await addRow("Region", ["South", "January", "Ola"])).bytes).match(/<w:tblHeader/g)).toHaveLength(1);
  });
});

describe.each([
  ["fields", false],
  ["fields in the short form", true],
])("editDocument on a document with %s", (_, simple) => {
  const src = fieldDocument(simple);
  const track = { author: "Legal team", date: "2026-12-01T09:00:00Z" };
  const edit = async (op: DocumentEditPlanInput["ops"][number], tracked = false) => ok(await editDocument(src, { ops: [op], ...(tracked ? { track } : {}) }));
  /** The short form written out, so both forms read the same. */
  const longForm = (xml: string) => {
    const char = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
    return xml
      .replace(/<w:fldSimple w:instr="([^"]*)"(\/?)>/g, (_m, code: string, empty: string) => `${char("begin")}<w:r><w:instrText>${code.replaceAll("&quot;", '"')}</w:instrText></w:r>${char(empty ? "end" : "separate")}`)
      .replaceAll("</w:fldSimple>", char("end"));
  };
  const paras = (xml: string) => longForm(xml).match(/<w:p>.*?<\/w:p>/gs) ?? [];
  const accept = (xml: string) => xml.replace(/<w:del .*?<\/w:del>/gs, "");
  const reject = (xml: string) => xml.replace(/<w:ins .*?<\/w:ins>/gs, "").replace(/delText/g, "t").replace(/delInstrText/g, "instrText");
  /** A paragraph as text, with each field as {code|result}. */
  const read = (p: string) =>
    [...p.matchAll(/fldCharType="(\w+)"|<w:(?:t|instrText)(?: [^>]*)?>([^<]*)|<w:(sym)/g)].map((m) => (m[1] ? { begin: "{", separate: "|", end: "}" }[m[1]] : m[3] ? "*" : m[2])).join("");
  const before = paras(doc(src)).map(read);
  const REF = "{ REF _Ref1 \\h |2}";
  const days = (n: string, ref = REF) => `Payment under section ${ref} is due within ${n} days.`;

  it("reads as the text on the page", async () => {
    expect(before[0]).toBe(days("30"));
    const r = await editDocument(src, { ops: [{ op: "add_comment", on: "under section 3", text: "x", author: "Ana Ruiz" }] });
    expect(r).toMatchObject({ ok: false, candidates: expect.arrayContaining(["Payment under section 2 is due within 30 days."]) });
  });

  it.each([false, true])("a rewrite that keeps the result of a field keeps the field (tracked: %s)", async (tracked) => {
    const r = await edit({ op: "replace_paragraph", anchor: { index: 1 }, text: "Payment under section 2 is due within 14 days." }, tracked);
    const xml = doc(r.bytes);
    expect(read(paras(accept(xml))[0]!)).toBe(days("14"));
    expect(xml.match(/<w:del /g) ?? []).toHaveLength(tracked ? 1 : 0);
    expect(r.warnings).toEqual([]);
  });

  it.each([false, true])("text across a field is replaced and the field stays (tracked: %s)", async (tracked) => {
    const r = await edit({ op: "replace_text", find: "section 2 is due", replace: "clause 2 falls due" }, tracked);
    const xml = doc(r.bytes);
    const changed = days("30").replace("section", "clause").replace("is due", "falls due");
    expect(read(paras(accept(xml))[0]!)).toBe(changed);
    expect(read(paras(reject(xml))[0]!)).toBe(tracked ? before[0] : changed);
  });

  it.each([false, true])("a new value for a calculated field becomes text, so it cannot change back (tracked: %s)", async (tracked) => {
    const r = await edit({ op: "replace_text", find: "section 2", replace: "section 3" }, tracked);
    const xml = doc(r.bytes);
    expect(read(paras(accept(xml))[0]!)).toBe(days("30", "3"));
    expect(read(paras(reject(xml))[0]!)).toBe(tracked ? before[0] : days("30", "3"));
    expect(xml).not.toMatch(/<w:del [^>]*><w:r><w:instrText/);
    expect(r.warnings.join()).toContain('"2" (REF)');
    expect((await validatePackage(r.bytes, "docx")).issues).toEqual([]);
  });

  it.each([false, true])("text added right after a field goes outside it (tracked: %s)", async (tracked) => {
    const r = await edit({ op: "replace_text", find: "section 2", replace: "section 2(a)" }, tracked);
    expect(read(paras(doc(r.bytes))[0]!)).toBe(days("30", `${REF}(a)`));
  });

  it("new link text keeps the link", async () => {
    const r = await edit({ op: "replace_text", find: "Our price list", replace: "The tariff" });
    expect(read(paras(doc(r.bytes))[1]!)).toBe(before[1]!.replace("Our price list", "The tariff"));
    expect(r.warnings).toEqual([]);
  });

  it("a rewrite keeps the objects in the paragraph and takes no look from them", async () => {
    const r = await edit({ op: "replace_paragraph", anchor: { index: 3 }, text: "Approved later by the full board." });
    const p = paras(doc(r.bytes))[2]!;
    expect(read(p)).toBe("Approved later* by the full board.");
    expect(p).toContain("<w:r><w:rPr><w:b/></w:rPr><w:sym ");
    expect(p.match(/<w:b\/>/g)).toHaveLength(1);
  });

  it("replacing a number everywhere leaves page numbers alone", async () => {
    const r = await edit({ op: "replace_text", find: "1", replace: "4", all: true });
    expect(read(paras(doc(r.bytes))[3]!)).toBe(before[3]!.replace("of 1", "of 4"));
  });

  it("an index entry stays when the text around it changes", async () => {
    const r = await edit({ op: "replace_text", find: "Interest is 8%", replace: "Interest is 9%" });
    expect(read(paras(doc(r.bytes))[4]!)).toBe(before[4]!.replace("8", "9"));
  });

  it("a tracked delete takes the fields along, and a rejected one brings them back", async () => {
    for (const i of [1, 2, 4, 5]) {
      const xml = doc((await edit({ op: "delete_paragraph", anchor: { index: i } }, true)).bytes);
      expect(read(paras(accept(xml))[i - 1]!)).toBe("");
      expect(read(paras(reject(xml))[i - 1]!)).toBe(before[i - 1]);
    }
  });

  it("a comment on a field goes around the whole field", async () => {
    const xml = doc((await edit({ op: "add_comment", on: "section 2", text: "Check this.", author: "Ana Ruiz" })).bytes);
    expect(paras(xml)[0]).toMatch(/fldCharType="end"\/><\/w:r><w:commentRangeEnd /);
  });
});

describe("editDocument on a field in the short form", () => {
  const track = { author: "Legal team", date: "2026-12-01T09:00:00Z" };
  const withField = (attrs: string) => {
    const pkg = new OfficePackage(fieldDocument(true));
    pkg.write("word/document.xml", pkg.need("word/document.xml").replace('<w:fldSimple w:instr=" REF _Ref1 \\h ">', `<w:fldSimple w:instr=" REF _Ref1 \\h "${attrs}>`));
    return pkg.save().bytes;
  };

  it("is left byte for byte when the edit does not change its result", async () => {
    const src = withField(' w:fldLock="1"');
    const r = ok(await editDocument(src, { track, ops: [{ op: "replace_text", find: "section 2 is due", replace: "clause 2 falls due" }] }));
    expect(doc(r.bytes)).toContain('<w:fldSimple w:instr=" REF _Ref1 \\h " w:fldLock="1"><w:r><w:t xml:space="preserve">2</w:t></w:r></w:fldSimple>');
  });

  it("keeps its lock in a tracked deletion", async () => {
    const src = withField(' w:fldLock="1" w:dirty="0"');
    const r = ok(await editDocument(src, { track, ops: [{ op: "delete_paragraph", anchor: { index: 1 } }] }));
    expect(doc(r.bytes)).toContain('<w:r><w:fldChar w:fldCharType="begin" w:fldLock="1" w:dirty="0"/></w:r><w:r><w:delInstrText xml:space="preserve"> REF _Ref1 \\h </w:delInstrText></w:r>');
    expect((await validatePackage(r.bytes, "docx")).issues).toEqual([]);
  });
});

describe("editDocument on a compiled document", () => {
  it("removes one candidate page break and leaves all other OOXML untouched", async () => {
    const built = await buildDocument({
      title: "Inspection handover",
      blocks: [{ kind: "list", style: "number", items: ["Review open work."] }, { kind: "pageBreak" }, { kind: "paragraph", text: "File the register." }],
    });
    if (!built.ok) throw new Error(built.feedback);
    const { paragraphs } = documentPageBreakCandidates(built.bytes);
    expect(paragraphs).toEqual([3]);
    const plan = { ops: [{ op: "remove_page_break", paragraph: paragraphs[0] }] };
    const dryRun = await editDocument(built.bytes, plan, { dryRun: true });
    expect(dryRun).toMatchObject({ ok: true, dryRun: true, parts: { changed: ["word/document.xml"] } });
    expect(dryRun).not.toHaveProperty("bytes");
    const repaired = ok(await editDocument(built.bytes, plan));
    const cmp = comparePackages(built.bytes, repaired.bytes);
    expect(cmp.changed).toEqual(["word/document.xml"]);
    expect(cmp.recompressed).toEqual([]);
    expect(doc(repaired.bytes)).toEqual(doc(built.bytes).replace("<w:p><w:pPr><w:pageBreakBefore/></w:pPr></w:p>", ""));
    expect(documentPageBreakCandidates(repaired.bytes)).toEqual({ paragraphs: [], omitted: 0 });
    expect(await editDocument(repaired.bytes, plan)).toMatchObject({ ok: false, op: 1 });
    expect(await editDocument(built.bytes, { ...plan, track: { author: "Reviewer" } })).toMatchObject({ ok: false, op: 1 });
  });

  it("offers run breaks within the response budget and excludes paragraphs with other content or properties", async () => {
    const src = new OfficePackage(handDocument());
    const xml = src.need("word/document.xml").replace(
      "<w:body>",
      '<w:body><w:p><w:pPr><w:pageBreakBefore w:val="0"/></w:pPr></w:p>' +
        '<w:p><w:r><w:br w:type="page"/><w:t>Keep this text.</w:t></w:r></w:p>' +
        "<w:p><w:pPr><w:pageBreakBefore/><w:sectPr/></w:pPr></w:p>" +
        '<w:p><w:r><w:br w:type="page"/></w:r></w:p>'.repeat(5),
    );
    src.write("word/document.xml", xml);
    const { bytes } = src.save();
    expect(documentPageBreakCandidates(bytes)).toEqual({ paragraphs: [4, 5, 6], omitted: 2 });
    for (const paragraph of [1, 2, 3]) {
      expect(await editDocument(bytes, { ops: [{ op: "remove_page_break", paragraph }] })).toMatchObject({ ok: false, op: 1 });
    }
    const edited = ok(await editDocument(bytes, { ops: [{ op: "remove_page_break", paragraph: 4 }] }));
    expect(doc(edited.bytes)).toEqual(xml.replace('<w:p><w:r><w:br w:type="page"/></w:r></w:p>', ""));
  });

  it("adds a section after the last one and keeps the rest of the package", async () => {
    const built = await buildDocument(EXAMPLE_DOCUMENT_SPEC);
    if (!built.ok) throw new Error(built.feedback);
    const outline = outlineDocument(built.bytes);
    const lastHeading = outline.filter((l) => / H1 /.test(` ${l}`)).pop() ?? outline[outline.length - 2]!;
    const heading = lastHeading.replace(/^.*?: /, "");
    const r = ok(
      await editDocument(built.bytes, {
        ops: [{ op: "insert_blocks", anchor: { heading }, position: "section_end", blocks: [{ kind: "heading", level: 1, text: "Contacts" }, { kind: "list", items: ["Finance: finance@example.com"] }] }],
      }),
    );
    const cmp = comparePackages(built.bytes, r.bytes);
    expect(cmp.changed).toEqual(["word/document.xml", "word/numbering.xml"].filter((n) => cmp.changed.includes(n)));
    expect(cmp.recompressed).toEqual([]);
    expect(await text(r.bytes)).toContain("Contacts");
    expect((await validatePackage(r.bytes, "docx")).issues).toEqual([]);
  });
});

describe("inserting a clause into a made contract", () => {
  it("continues the clause numbering at the neighbour's level (3.3 is followed by 3.4)", async () => {
    const built = await buildDocument(
      {
        title: "Service agreement",
        blocks: [
          { kind: "list", style: "clauses", items: [{ text: "Scope", level: 0 }, { text: "Services", level: 1 }, { text: "Support", level: 1 }, { text: "Fees", level: 0 }, { text: "Monthly fee", level: 1 }] },
        ],
      },
    );
    if (!built.ok) throw new Error(built.feedback);
    const before = doc(built.bytes);
    const numOf = (xml: string, t: string) => new RegExp(`<w:ilvl w:val="(\\d)"/><w:numId w:val="(\\d+)"/>(?:(?!</w:p>).)*?${t}`, "s").exec(xml)?.slice(1, 3);
    const [lvl, id] = numOf(before, "Support")!;
    const r = ok(await editDocument(built.bytes, { ops: [{ op: "insert_blocks", anchor: { text: "Support" }, position: "after", blocks: [{ kind: "list", style: "clauses", items: ["Response times"] }] }] }));
    expect(numOf(doc(r.bytes), "Response times")).toEqual([lvl, id]);
    expect((await validatePackage(r.bytes, "docx")).issues).toEqual([]);
  });
});

describe("filling the placeholders of a made document", () => {
  it("gives a filled value the look of the text around it; a placeholder left unfilled keeps its dark red", async () => {
    const built = await buildDocument({
      title: "Supplier form",
      blocks: [
        { kind: "paragraph", text: "Supplier: [[Supplier name]], VAT number [[VAT number]]." },
        { kind: "paragraph", text: "[[Contact person]]" },
      ],
    });
    if (!built.ok) throw new Error(built.feedback);
    expect(doc(built.bytes)).toContain('<w:color w:val="A4161A"/>');
    const r = ok(await editDocument(built.bytes, { ops: [{ op: "fill_placeholders", values: { "Supplier name": "Birchwood Paper Ltd", "Contact person": "Hannah Cole" } }] }));
    const xml = doc(r.bytes);
    const runOf = (t: string) => new RegExp(`<w:r>(?:(?!</w:r>).)*?>${t}</w:t></w:r>`, "s").exec(xml)?.[0] ?? "";
    const look = (run: string) => /<w:rPr>.*?<\/w:rPr>/s.exec(run)?.[0] ?? "";
    expect(runOf("Birchwood Paper Ltd")).not.toMatch(/A4161A|<w:b\/>/);
    expect(look(runOf("Birchwood Paper Ltd"))).toBe(look(runOf("Supplier: ")));
    // Alone in its paragraph: no neighbour to copy, the placeholder look is dropped.
    expect(runOf("Hannah Cole")).not.toMatch(/A4161A|<w:b\/>|highlight/);
    expect(runOf("\\[\\[VAT number\\]\\]")).toContain('<w:color w:val="A4161A"/>');
    expect((await validatePackage(r.bytes, "docx")).issues).toEqual([]);
  });
});

describe("placeholders in inserted blocks", () => {
  it("look like the placeholders a made document has: bold dark red, no highlight", async () => {
    const built = await buildDocument({ title: "Memo", blocks: [{ kind: "heading", level: 1, text: "Terms" }, { kind: "paragraph", text: "Paid monthly." }] });
    if (!built.ok) throw new Error(built.feedback);
    const r = ok(await editDocument(built.bytes, { ops: [{ op: "insert_blocks", anchor: { heading: "Terms" }, position: "section_end", blocks: [{ kind: "paragraph", text: "Fee: [[Monthly fee]]." }] }] }));
    const run = /<w:r>(?:(?!<\/w:r>).)*?Monthly fee(?:(?!<\/w:r>).)*?<\/w:r>/s.exec(doc(r.bytes))![0];
    expect(run).toContain('<w:b/><w:bCs/><w:color w:val="A4161A"/>');
    expect(run).not.toContain("highlight");
  });
});

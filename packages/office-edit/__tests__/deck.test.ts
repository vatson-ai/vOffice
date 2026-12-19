import { buildDeck } from "@vatsonai/office-compile";
import { readText } from "@vatsonai/office-read";
import { validatePackage } from "@vatsonai/office-render";
import { EXAMPLE_DECK_SPEC } from "@vatsonai/office-spec";
import { comparePackages, deckTextBoxCandidates, editDeck, outlineDeck, type EditResult, type EditSuccess } from "../src/index";
import { OfficePackage } from "../src/package";
import { Deck } from "../src/pptx/deck";
import { handDeck } from "./fixtures";

function ok(r: EditResult): EditSuccess & { bytes: Uint8Array } {
  if (!r.ok) throw new Error(`${r.error} | candidates: ${r.candidates.join("; ")}`);
  return r as EditSuccess & { bytes: Uint8Array };
}

const text = async (bytes: Uint8Array) => (await readText(bytes, { kind: "pptx" })).text;
const part = (bytes: Uint8Array, name: string) => new OfficePackage(bytes).need(name);

let compiled: Uint8Array;
let src: Uint8Array;

beforeAll(async () => {
  const built = await buildDeck(EXAMPLE_DECK_SPEC, { render: "never" });
  if (!built.ok) throw new Error(built.feedback);
  compiled = built.bytes;
  src = handDeck(compiled);
});

describe("editDeck on a PowerPoint-shaped deck", () => {
  it("outlines slides, layouts, shapes and charts", () => {
    const o = outlineDeck(src).join("\n");
    expect(o).toContain('Slide 2 [layout "Title and Content"]: "Three suppliers to keep"');
    expect(o).toContain("Content Placeholder 2 (body)");
    expect(o).toMatch(/Slide 3 .*\n.*\n\s+chart/);
    expect(o).toContain("Layouts: Title Slide, Title and Content, Title Only");
  });

  it("replaces text across runs and leaves the other slides byte-identical", async () => {
    const r = ok(await editDeck(src, { ops: [{ op: "replace_text", find: "{{Client}}", replace: "Bolt Kft." }] }));
    expect(await text(r.bytes)).toContain("Prepared for Bolt Kft.");
    expect(part(r.bytes, "ppt/slides/slide1.xml")).toContain('<a:rPr lang="en-GB" dirty="0" b="1"/><a:t>Bolt Kft.</a:t>');
    const cmp = comparePackages(src, r.bytes);
    expect(cmp.changed).toEqual(["ppt/slides/slide1.xml"]);
    expect(cmp.recompressed).toEqual([]);
  });

  it("fits one partially clipped text box by ID and preserves the rest of the package", async () => {
    const pkg = new OfficePackage(src);
    const slide = "ppt/slides/slide2.xml";
    const xml = pkg.need(slide);
    const box = (id: number, x: number, rotation = "") =>
      `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Caption"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm${rotation}><a:off x="${x}" y="5000000"/><a:ext cx="3000000" cy="500000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:p><a:r><a:t>Keep this caption</a:t></a:r></a:p></p:txBody></p:sp>`;
    pkg.write(slide, xml.replace("</p:spTree>", `${box(90, -500000)}${box(91, -500000, ' rot="60000"')}${box(92, -3000000)}${box(93, 500000)}</p:spTree>`));
    const seeded = pkg.save().bytes;
    expect(deckTextBoxCandidates(seeded, [1])).toEqual({ candidates: [], omitted: 0 });
    expect(deckTextBoxCandidates(seeded, [2])).toEqual({ candidates: [{ slide: 2, shapeId: 90, text: '"Keep this caption"' }], omitted: 0 });
    const plan = { ops: [{ op: "fit_text_box", slide: 2, shapeId: 90 }] };
    const dryRun = await editDeck(seeded, plan, { dryRun: true });
    expect(dryRun).toMatchObject({ ok: true, dryRun: true });
    expect(dryRun).not.toHaveProperty("bytes");
    const result = ok(await editDeck(seeded, plan));
    expect(comparePackages(seeded, result.bytes)).toMatchObject({ changed: [slide], recompressed: [], added: [], removed: [] });
    expect(part(result.bytes, slide)).toBe(part(seeded, slide).replace('x="-500000"', 'x="228600"'));
    expect(await text(result.bytes)).toEqual(await text(seeded));
    for (const shapeId of [90, 91, 92, 93, 94]) {
      expect(await editDeck(result.bytes, { ops: [{ op: "fit_text_box", slide: 2, shapeId }] })).toMatchObject({ ok: false, op: 1 });
    }
  });

  it("sets the text of a placeholder keeping paragraph levels and run formatting", async () => {
    const r = ok(await editDeck(src, { ops: [{ op: "set_text", slide: "Three suppliers to keep", shape: { placeholder: "body" }, text: ["Acme delivers on time", { text: "Late once in Q4", level: 1 }, "Beta has the best price", "Gamma joins in January"] }] }));
    const xml = part(r.bytes, "ppt/slides/slide2.xml");
    expect(xml).toContain('<a:p><a:pPr lvl="1"/><a:r><a:rPr lang="en-GB" dirty="0"/><a:t>Late once in Q4</a:t></a:r></a:p>');
    expect(xml).toContain("Gamma joins in January");
    expect(r.changes[0]).toContain("Content Placeholder 2");
  });

  it("adds slides on the deck's own layouts and keeps sections in step", async () => {
    const r = ok(
      await editDeck(src, {
        ops: [
          { op: "add_slide", position: 3, slide: { kind: "bullets", title: "Next steps", bullets: ["Sign Gamma", { text: "Legal review first", level: 1 }], notes: "Ask for a decision." } },
          { op: "add_slide", slide: { kind: "table", title: "Prices", columns: ["Supplier", "Price"], rows: [["Acme", 120], ["Beta", 95]] } },
          { op: "add_slide", slide: { kind: "chart", title: "Orders by quarter", chart: { type: "column", categories: ["Q1", "Q2"], series: [{ name: "Orders", values: [10, 14] }] } } },
        ],
      }),
    );
    expect(r.changes[0]).toContain('as slide 3 on layout "Title and Content"');
    expect(r.changes[1]).toContain('on layout "Title Only"');
    const o = outlineDeck(r.bytes).join("\n");
    expect(o).toMatch(/Slide 3 \[layout "Title and Content"\]: "Next steps"/);
    expect(o).toMatch(/Slide 6 \[layout "Title Only"\]: "Orders by quarter"[\s\S]*chart/);
    const slide = new OfficePackage(r.bytes);
    const added = slide.names.filter((n) => /^ppt\/slides\/slide\d+\.xml$/.test(n));
    expect(added.length).toBe(6);
    // The bullets went into the layout's body placeholder (idx 1): the master's bullets and sizes apply.
    expect(part(r.bytes, "ppt/slides/slide4.xml")).toContain('<p:ph idx="1"/>');
    // No notes master in this deck: the notes are reported, not lost silently.
    expect(r.warnings.join(" ")).toContain("no notes master");
    const pres = part(r.bytes, "ppt/presentation.xml");
    expect(pres).toContain('<p14:sldIdLst><p14:sldId id="257"/><p14:sldId id="259"/><p14:sldId id="258"/><p14:sldId id="260"/><p14:sldId id="261"/></p14:sldIdLst>');
    expect(part(r.bytes, "docProps/app.xml")).toContain("<Slides>6</Slides>");
    expect((await validatePackage(r.bytes, "pptx")).issues).toEqual([]);
  });

  it("deletes a slide with its chart and embedded workbook", async () => {
    const r = ok(await editDeck(src, { ops: [{ op: "delete_slide", slide: 3 }] }));
    const cmp = comparePackages(src, r.bytes);
    expect(cmp.removed.sort()).toEqual(["ppt/charts/_rels/chart1.xml.rels", "ppt/charts/chart1.xml", "ppt/embeddings/Microsoft_Excel_Worksheet1.xlsx", "ppt/slides/_rels/slide3.xml.rels", "ppt/slides/slide3.xml"]);
    const pres = part(r.bytes, "ppt/presentation.xml");
    expect(pres).not.toContain('id="258"');
    expect(part(r.bytes, "[Content_Types].xml")).not.toContain("slide3.xml");
    expect((await validatePackage(r.bytes, "pptx")).issues).toEqual([]);
  });

  it("moves a slide and keeps sections in order", async () => {
    const r = ok(await editDeck(src, { ops: [{ op: "move_slide", slide: 3, to: 1 }] }));
    expect(outlineDeck(r.bytes)[0]).toContain('Slide 1 [layout "Title Only"]: "Sales by month"');
    const pres = part(r.bytes, "ppt/presentation.xml");
    expect(pres).toContain('<p:sldIdLst><p:sldId id="258" r:id="rId4"/><p:sldId id="256" r:id="rId2"/><p:sldId id="257" r:id="rId3"/></p:sldIdLst>');
    expect(pres).toContain('<p14:sldIdLst><p14:sldId id="258"/><p14:sldId id="256"/></p14:sldIdLst>');
  });

  it("updates a native chart: series, categories, caches and the embedded workbook", async () => {
    const r = ok(
      await editDeck(src, {
        ops: [{ op: "update_chart", slide: "Sales by month", categories: ["Jan", "Feb", "Mar", "Apr"], series: [{ name: "Revenue", values: [10, 12, 15, 18] }, { name: "Cost", values: [8, 9, 9, 10] }, { name: "Margin", values: [2, 3, 6, 8] }] }],
      }),
    );
    const chart = part(r.bytes, "ppt/charts/chart1.xml");
    expect((chart.match(/<c:ser>/g) ?? []).length).toBe(3);
    expect(chart).toContain("<c:f>Sheet1!$D$2:$D$5</c:f>");
    expect(chart).toContain('<c:pt idx="3"><c:v>Apr</c:v></c:pt>');
    expect(chart).toContain('<c:pt idx="3"><c:v>8</c:v></c:pt>');
    const embedded = new OfficePackage(r.bytes).bytes("ppt/embeddings/Microsoft_Excel_Worksheet1.xlsx")!;
    const sheet = (await readText(embedded, { kind: "xlsx" })).text;
    expect(sheet).toContain("Revenue | Cost | Margin");
    expect(sheet).toContain("Apr | 18 | 10 | 8");
    expect((await validatePackage(r.bytes, "pptx")).issues).toEqual([]);
    expect((await validatePackage(embedded, "xlsx")).issues).toEqual([]);
  });

  it("names a missing slide or shape with candidates", async () => {
    const r = await editDeck(src, { ops: [{ op: "set_text", slide: "Three supplier", shape: { name: "Body 9" }, text: "x" }] });
    expect(r.ok).toBe(false);
    if (r.ok) return;
    expect(r.error).toContain('No shape named "Body 9" on slide 2');
    expect(r.candidates.join("\n")).toContain("Content Placeholder 2 (body)");
  });
});

describe("editDeck on a compiled deck", () => {
  it("adds a slide that copies the deck's own layout when it has no typed layouts", async () => {
    const r = ok(await editDeck(compiled, { ops: [{ op: "add_slide", position: 2, slide: { kind: "bullets", title: "Agenda", bullets: ["Results", "Plan"] } }, { op: "replace_text", find: "Agenda", replace: "Today" }] }));
    expect(await text(r.bytes)).toContain("Today");
    const cmp = comparePackages(compiled, r.bytes);
    expect(cmp.recompressed).toEqual([]);
    expect(cmp.changed.sort()).toEqual(["[Content_Types].xml", "docProps/app.xml", "ppt/_rels/presentation.xml.rels", "ppt/presentation.xml"]);
    expect((await validatePackage(r.bytes, "pptx")).issues).toEqual([]);
  });

  it("puts a closing slide on the cover's layout with text that reads on its background", async () => {
    const cover = /\[layout "([^"]+)"\]/.exec(outlineDeck(compiled)[0]!)![1];
    const r = ok(await editDeck(compiled, { ops: [{ op: "add_slide", slide: { kind: "closing", title: "Questions" } }] }));
    expect(r.changes[0]).toContain(`on layout "${cover}"`);
    const pkg = new OfficePackage(r.bytes);
    const name = pkg.names.filter((n) => /^ppt\/slides\/slide\d+\.xml$/.test(n)).sort((x, y) => Number(/(\d+)\.xml/.exec(y)![1]) - Number(/(\d+)\.xml/.exec(x)![1]))[0]!;
    const layout = pkg.need(pkg.related(name, "slideLayout")[0]!.name);
    // The compiled cover is dark: the new title is white, not the master's dark text, set on the slide
    // or inherited from the cover layout's own title placeholder.
    expect(layout).toMatch(/<p:bg><p:bgPr><a:solidFill><a:srgbClr val="1F2937"\/>/);
    const layoutTitle = /<p:sp>(?:(?!<\/p:sp>)[\s\S])*type="title"(?:(?!<\/p:sp>)[\s\S])*<\/p:sp>/.exec(layout)?.[0] ?? "";
    expect(pkg.need(name).includes('<a:srgbClr val="FFFFFF"/>') || layoutTitle.includes('<a:srgbClr val="FFFFFF"/>')).toBe(true);
  });
});

describe("add_slide keeps the look of each slide kind", () => {
  const newest = (bytes: Uint8Array) => {
    const pkg = new OfficePackage(bytes);
    const name = pkg.names.filter((n) => /^ppt\/slides\/slide\d+\.xml$/.test(n)).sort((x, y) => Number(/(\d+)\.xml/.exec(y)![1]) - Number(/(\d+)\.xml/.exec(x)![1]))[0]!;
    return { pkg, name, xml: pkg.need(name) };
  };

  it("in a deck made by create_deck: cards, timeline and kpis come out as the engine draws them, in the deck's colours, with the slide number", async () => {
    const built = await buildDeck(
      { title: "Plan", footer: "Northwind · Plan", theme: { colors: { accent: "7C3AED", accent2: "059669" } }, slides: [{ kind: "title", title: "Plan" }, { kind: "bullets", title: "Today", bullets: ["One", "Two"] }] },
      { render: "never" },
    );
    if (!built.ok) throw new Error(built.feedback);
    for (const slide of [
      { kind: "cards", title: "Three bets", cards: [{ title: "Speed", body: "Ship weekly" }, { title: "Price", body: "Hold" }, { title: "Reach", body: "Two regions" }] },
      { kind: "timeline", title: "Roadmap", steps: [{ label: "Q1", title: "Pilot" }, { label: "Q2", title: "Launch" }, { label: "Q3", title: "Scale" }] },
      { kind: "kpis", title: "Where we are", items: [{ value: "42", label: "Customers" }, { value: "96%", label: "Retention" }, { value: "3", label: "Regions" }] },
    ] as const) {
      const r = ok(await editDeck(built.bytes, { ops: [{ op: "add_slide", position: 2, slide }] }));
      expect(r.warnings).toEqual([]);
      const { pkg, name, xml } = newest(r.bytes);
      // Engine shapes in the deck's accent, not a bullet list.
      expect(xml).toContain('<a:srgbClr val="7C3AED"/>');
      expect(xml).not.toMatch(/<a:buChar/);
      // The slide number and the content layout of the deck.
      expect(xml).toContain('type="slidenum"');
      expect(new Deck(pkg).layoutName(pkg.related(name, "slideLayout")[0]!.name)).toBe("OFFICE_CONTENT");
      expect((await validatePackage(r.bytes, "pptx")).issues).toEqual([]);
    }
  });

  it("in a deck made by create_deck: a chart takes the deck's colours", async () => {
    const built = await buildDeck({ title: "Plan", theme: { colors: { accent: "7C3AED", accent2: "059669" } }, slides: [{ kind: "chart", title: "Orders", chart: { type: "column", categories: ["Q1", "Q2"], series: [{ name: "A", values: [1, 2] }, { name: "B", values: [2, 3] }] } }] }, { render: "never" });
    if (!built.ok) throw new Error(built.feedback);
    const r = ok(await editDeck(built.bytes, { ops: [{ op: "add_slide", slide: { kind: "chart", title: "Revenue", chart: { type: "column", categories: ["Q1", "Q2"], series: [{ name: "Revenue", values: [10, 14] }] } } }] }));
    const { pkg, name } = newest(r.bytes);
    const chart = pkg.need(pkg.related(name, "chart")[0]!.name);
    expect(chart).toContain("7C3AED");
    expect(chart).not.toContain("4472C4");
  });

  it("in another deck: a content slide never goes on the cover's layout, and a flattened kind says so", async () => {
    const r = ok(await editDeck(src, { ops: [{ op: "add_slide", slide: { kind: "cards", title: "Bets", cards: [{ title: "Speed" }, { title: "Price" }] } }] }));
    expect(r.changes[0]).not.toContain('layout "Title Slide"');
    expect(r.warnings.join(" ")).toContain("cards slide keeps its own look only in decks made by create_deck");
  });
});

describe("speaker notes and table cells", () => {
  it("set_notes replaces a slide's notes, or adds notes to a slide without them", async () => {
    const built = await buildDeck({ title: "Plan", slides: [{ kind: "bullets", title: "Today", bullets: ["One"], notes: "Old note" }, { kind: "bullets", title: "Next", bullets: ["Two"] }] }, { render: "never" });
    if (!built.ok) throw new Error(built.feedback);
    const r = ok(await editDeck(built.bytes, { ops: [{ op: "set_notes", slide: 1, text: "Say the number first.\nThen the ask." }, { op: "set_notes", slide: "Next", text: "Pause here." }] }));
    const pkg = new OfficePackage(r.bytes);
    const d = new Deck(pkg);
    const [one, two] = d.slides();
    const notesOf = (part: string) => pkg.need(pkg.related(part, "notesSlide")[0]!.name);
    expect(notesOf(one!.part)).toContain("Say the number first.");
    expect(notesOf(one!.part)).toContain("Then the ask.");
    expect(notesOf(one!.part)).not.toContain("Old note");
    expect(notesOf(two!.part)).toContain("Pause here.");
    expect((await validatePackage(r.bytes, "pptx")).issues).toEqual([]);
  });

  it("set_table_cell sets one cell by row label and column header, keeping its formatting", async () => {
    const built = await buildDeck({ title: "Plan", slides: [{ kind: "table", title: "Prices", columns: ["Supplier", "Price"], rows: [["Acme", 120], ["Beta", 95]] }] }, { render: "never" });
    if (!built.ok) throw new Error(built.feedback);
    const before = part(built.bytes, "ppt/slides/slide1.xml");
    const r = ok(await editDeck(built.bytes, { ops: [{ op: "set_table_cell", slide: "Prices", row: "Beta", column: "Price", text: "90" }] }));
    const xml = part(r.bytes, "ppt/slides/slide1.xml");
    expect(r.changes[0]).toContain('row 3, column 2: "95" -> "90"');
    const runOf = (x: string, t: string) => new RegExp(`<a:r>(?:(?!</a:r>).)*?<a:t>${t}</a:t></a:r>`, "s").exec(x)?.[0].replace(/<a:t>.*<\/a:t>/, "");
    expect(runOf(xml, "90")).toBe(runOf(before, "95"));
    const bad = await editDeck(built.bytes, { ops: [{ op: "set_table_cell", slide: 1, row: "Gamma", column: 2, text: "1" }] });
    expect(bad).toMatchObject({ ok: false, error: expect.stringContaining('No row "Gamma"') });
  });
});

describe("replacing a placeholder in a made deck", () => {
  it("gives the new text the look of the text around it, not the placeholder's dark red and bold", async () => {
    const built = await buildDeck({ title: "Launch", slides: [{ kind: "bullets", title: "Budget", bullets: ["Total budget: [[Budget, EUR]] for Q1"] }] }, { render: "never" });
    if (!built.ok) throw new Error(built.feedback);
    const slide = (b: Uint8Array) => part(b, "ppt/slides/slide1.xml");
    expect(slide(built.bytes)).toMatch(/A4161A/);
    const r = ok(await editDeck(built.bytes, { ops: [{ op: "replace_text", find: "[[Budget, EUR]]", replace: "EUR 90,000" }] }));
    const xml = slide(r.bytes);
    const runOf = (t: string) => new RegExp(`<a:r>(?:(?!</a:r>).)*?<a:t>${t}</a:t></a:r>`, "s").exec(xml)?.[0] ?? "";
    const look = (run: string) => /<a:rPr[\s\S]*?(?:\/>|<\/a:rPr>)/.exec(run)?.[0] ?? "";
    expect(runOf("EUR 90,000")).not.toMatch(/A4161A/);
    expect(look(runOf("EUR 90,000"))).toBe(look(runOf("Total budget: ")));
  });
});

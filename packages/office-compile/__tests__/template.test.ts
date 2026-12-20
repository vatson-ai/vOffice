import { readText } from "@vatsonai/office-read";
import { findOfficeTools, renderToPngs } from "@vatsonai/office-render";
import { type DeckSpecInput, EXAMPLE_DECK_SPEC, EXAMPLE_DOCUMENT_SPEC, EXAMPLE_WORKBOOK_SPEC, parseDeckSpec } from "@vatsonai/office-spec";
import { extractStyle, readMaster } from "@vatsonai/office-style";
import { openZip } from "@vatsonai/office-read";
import JSZip from "jszip";
import { buildDeck, buildDocument, buildWorkbook, deckThemeFromTemplate, pickLayout } from "../src";
import { corporateDocx, darkPptx, harborXlsx } from "../../office-style/__tests__/fixtures/templates";

const part = async (bytes: Uint8Array, name: string) => (await JSZip.loadAsync(bytes)).file(name)?.async("string") ?? null;
const parts = async (bytes: Uint8Array) => Object.keys((await JSZip.loadAsync(bytes)).files);

describe("Word template", () => {
  it("keeps the template's styles, numbering, theme, page setup, header and footer", async () => {
    const template = await corporateDocx();
    const built = await buildDocument(EXAMPLE_DOCUMENT_SPEC, { template });
    if (!built.ok) throw new Error(built.feedback);
    expect(built.package.issues).toEqual([]);

    const doc = (await part(built.bytes, "word/document.xml"))!;
    const styles = (await part(built.bytes, "word/styles.xml"))!;
    // Template parts kept byte for byte.
    expect(await part(built.bytes, "word/theme/theme1.xml")).toBe(await part(template, "word/theme/theme1.xml"));
    expect(await part(built.bytes, "word/header1.xml")).toBe(await part(template, "word/header1.xml"));
    expect(await part(built.bytes, "word/footer1.xml")).toBe(await part(template, "word/footer1.xml"));
    expect(styles).toContain('w:styleId="berschrift1"');
    // Headings mapped by role onto the template's localised ids.
    expect((doc.match(/<w:pStyle w:val="berschrift1"\/>/g) ?? []).length).toBe(2);
    expect(doc).toContain('<w:pStyle w:val="berschrift2"/>');
    expect(doc).not.toMatch(/w:val="Heading[12]"/);
    // Heading 3 is missing in the template: added without our font or colour.
    expect(styles).toMatch(/w:styleId="Heading3"/);
    expect(/<w:style\b[^>]*w:styleId="Heading3"[\s\S]*?<\/w:style>/.exec(styles)![0]).not.toMatch(/rFonts|w:color/);
    // Lists on the template's list styles and numbering; the numbered list restarts.
    expect(doc).toContain('<w:pStyle w:val="ListBullet"/>');
    expect(doc).toContain('<w:pStyle w:val="ListNumber"/>');
    const numbering = (await part(built.bytes, "word/numbering.xml"))!;
    expect(numbering).toMatch(/<w:num w:numId="\d+"><w:abstractNumId w:val="11"\/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"\/>/);
    expect(numbering).toContain('<w:color w:val="C9A227"/>');
    // Table on the template's table style, our borders and shading gone.
    expect(doc).toContain('<w:tblStyle w:val="NorthwindTable"/>');
    expect(doc).not.toContain("<w:tblBorders>");
    expect(doc).not.toContain('w:fill="F3F4F6"');
    // Subtitle on the template's Subtitle style; page setup from the template.
    expect(doc).toContain('<w:pStyle w:val="Subtitle"/>');
    expect(doc).toMatch(/<w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1701"/);
    expect(doc).toContain('r:id="rIdHdr"');
    // None of the template's text; ours instead.
    const text = (await readText(built.bytes)).text;
    expect(text).toContain("Supplier review 2026");
    expect(text).not.toContain("Market entry assessment");
    expect(text).not.toContain("Nordic");
    // Our language and title; the template's author and notes gone.
    expect(styles).toMatch(/<w:lang w:val="en-US"/);
    const core = (await part(built.bytes, "docProps/core.xml"))!;
    expect(core).toContain("<dc:title>Supplier review 2026</dc:title>");
    expect(core).not.toMatch(/Template Author|template notes/);
    expect(built.template!.notes.join(" ")).toMatch(/Heading 3/);
  });

  it("uses the spec's header and footer when the template has none, and adds list formats it lacks", async () => {
    const zip = await JSZip.loadAsync(await corporateDocx());
    const doc = (await zip.file("word/document.xml")!.async("string")).replace(/<w:(header|footer)Reference\b[^>]*\/>/g, "");
    zip.file("word/document.xml", doc);
    zip.remove("word/numbering.xml");
    const rels = (await zip.file("word/_rels/document.xml.rels")!.async("string")).replace(/<Relationship Id="rId2"[^>]*\/>/, "");
    zip.file("word/_rels/document.xml.rels", rels);
    const styles = (await zip.file("word/styles.xml")!.async("string")).replace(/<w:numPr>[\s\S]*?<\/w:numPr>/g, "");
    zip.file("word/styles.xml", styles);
    const template = await zip.generateAsync({ type: "uint8array" });
    const built = await buildDocument(EXAMPLE_DOCUMENT_SPEC, { template });
    if (!built.ok) throw new Error(built.feedback);
    expect(built.package.issues).toEqual([]);
    const text = (await readText(built.bytes)).text;
    expect(text).toContain("Supplier review 2026");
    const out = (await part(built.bytes, "word/document.xml"))!;
    expect(out).toMatch(/<w:headerReference w:type="default" r:id="[^"]+"\/>/);
    expect(out).toMatch(/<w:footerReference w:type="default"/);
    expect(await part(built.bytes, "word/numbering.xml")).toMatch(/<w:numFmt w:val="bullet"\/>/);
    // The list format copied in carries no attribute from a namespace the template's numbering part does not declare.
    expect(await part(built.bytes, "word/numbering.xml")).not.toMatch(/ w15:/);
    expect((await parts(built.bytes)).filter((p) => /header\d*\.xml$/.test(p))).toHaveLength(2);
  });

  it("refuses a template of another kind", async () => {
    await expect(buildDocument(EXAMPLE_DOCUMENT_SPEC, { template: await darkPptx() })).rejects.toThrow(/not a Word document/);
  });

  it("leaves the template out, with a note, for parts it cannot carry (contents, clauses, comments)", async () => {
    const spec = {
      ...EXAMPLE_DOCUMENT_SPEC,
      comments: [{ id: "c1", author: "Reviewer", text: "Check this" }],
      blocks: [
        { kind: "toc" },
        { kind: "heading", level: 1, text: "Terms" },
        { kind: "list", style: "clauses", items: ["Scope", "Payment"] },
        { kind: "paragraph", text: "Agreed.", comment: "c1" },
      ],
    };
    const built = await buildDocument(spec, { template: await corporateDocx() });
    if (!built.ok) throw new Error(built.feedback);
    expect(built.package.issues).toEqual([]);
    expect(built.template?.notes.join(" ")).toMatch(/not applied.*table of contents.*clause numbering.*comments/);
    expect((await readText(built.bytes)).text).toContain("Payment");
  });
});

describe("PowerPoint template", () => {
  it("derives the deck theme from the master", async () => {
    const parsed = parseDeckSpec(EXAMPLE_DECK_SPEC);
    if (!parsed.ok) throw new Error("spec");
    const { theme, aspect } = deckThemeFromTemplate(await darkPptx(), parsed.spec.theme);
    expect(aspect).toBe("16:9");
    expect(theme).toEqual({ headFont: "Georgia", bodyFont: "Verdana", colors: { ink: "FFFFFF", paper: "0B1F33", accent: "F2A541", accent2: "3FB8AF", muted: "E8EEF4" } });
  });

  it("picks layouts by type, placeholders and name", async () => {
    const { layouts } = readMaster(openZip(await darkPptx()))!;
    expect(pickLayout(layouts, "title")!.name).toBe("Midnight Title");
    expect(pickLayout(layouts, "closing")!.name).toBe("Midnight Title");
    expect(pickLayout(layouts, "section")!.name).toBe("Midnight Section");
    expect(pickLayout(layouts, "twoColumn")!.name).toBe("Midnight Two Content");
    for (const kind of ["bullets", "chart", "table", "stat", "timeline", "imageText"] as const) expect(pickLayout(layouts, kind)!.name).toBe("Midnight Content");
    // Without types, placeholders and names decide.
    const untyped = layouts.map((l) => ({ ...l, type: null }));
    expect(pickLayout(untyped, "title")!.name).toBe("Midnight Title");
    expect(pickLayout(untyped, "section")!.name).toBe("Midnight Section");
    expect(pickLayout(untyped, "twoColumn")!.name).toBe("Midnight Two Content");
    expect(pickLayout(untyped, "bullets")!.name).toBe("Midnight Content");
  });

  it("keeps theme, master, layouts and size; replaces the slides; maps placeholders", async () => {
    const template = await darkPptx();
    const built = await buildDeck(EXAMPLE_DECK_SPEC, { template, render: "never" });
    if (!built.ok) throw new Error(built.feedback);
    expect(built.package.issues).toEqual([]);
    expect(await part(built.bytes, "ppt/theme/theme1.xml")).toBe(await part(template, "ppt/theme/theme1.xml"));
    expect(await part(built.bytes, "ppt/slideMasters/slideMaster1.xml")).toBe(await part(template, "ppt/slideMasters/slideMaster1.xml"));
    for (let i = 1; i <= 5; i++) expect(await part(built.bytes, `ppt/slideLayouts/slideLayout${i}.xml`)).toBe(await part(template, `ppt/slideLayouts/slideLayout${i}.xml`));
    const pres = (await part(built.bytes, "ppt/presentation.xml"))!;
    expect(pres).toContain('<p:sldSz cx="9144000" cy="5143500"/>');
    expect((pres.match(/<p:sldId\b/g) ?? []).length).toBe(EXAMPLE_DECK_SPEC.slides.length);
    // No master or layout of ours came along.
    const names = await parts(built.bytes);
    expect(names.filter((n) => /slideMasters\/slideMaster\d+\.xml$/.test(n))).toHaveLength(1);
    expect(names.filter((n) => /slideLayouts\/slideLayout\d+\.xml$/.test(n))).toHaveLength(5);

    const text = (await readText(built.bytes)).text;
    expect(text).not.toMatch(/Template sample|Where we stand today/);
    expect(text).toContain("Quarterly business review");

    const slideRels = async (n: number) => (await part(built.bytes, `ppt/slides/_rels/slide${n}.xml.rels`))!;
    const slide = async (n: number) => (await part(built.bytes, `ppt/slides/slide${n}.xml`))!;
    expect(await slideRels(1)).toContain("slideLayouts/slideLayout1.xml"); // title
    expect(await slideRels(2)).toContain("slideLayouts/slideLayout3.xml"); // section
    expect(await slideRels(3)).toContain("slideLayouts/slideLayout2.xml"); // bullets
    expect(await slideRels(4)).toContain("slideLayouts/slideLayout4.xml"); // two columns
    // Cover title and subtitle are the layout's placeholders, with no position or colour of ours.
    const cover = await slide(1);
    expect(cover).toContain('<p:ph type="ctrTitle"/>');
    expect(cover).toContain('<p:ph type="subTitle" idx="1"/>');
    expect(cover).not.toMatch(/<a:srgbClr val="FFFFFF"\/>/);
    // The bullets slide's list is the layout's body placeholder: template bullets and sizes.
    const bullets = await slide(3);
    expect(bullets).toContain('<p:ph idx="1"/>');
    expect(bullets).toContain('<p:ph type="title"/>');
    expect(bullets).not.toContain("<a:buChar");
    expect(bullets).toContain('<a:pPr lvl="1"/>');
    // Slide numbers and footer on the layout's placeholders.
    expect(bullets).toContain('<p:ph type="sldNum" sz="quarter" idx="12"/>');
    expect(bullets).toMatch(/<p:ph type="ftr" sz="quarter" idx="11"\/>[\s\S]*Northwind Supply/);
    // Charts carry the template's accents and body font.
    const chart = (await part(built.bytes, "ppt/charts/chart1.xml"))!;
    expect(chart).toContain('<a:srgbClr val="F2A541"/>');
    expect(chart).toContain('typeface="Verdana"');
    // Speaker notes survive on a notes master (the template has none, ours came along).
    expect(pres).toMatch(/<p:notesMasterIdLst><p:notesMasterId r:id="[^"]+"\/><\/p:notesMasterIdLst>/);
    expect(built.template!.notes[0]).toMatch(/Layouts used: Midnight Title/);
  });

  it("refuses a template without a slide master", async () => {
    await expect(buildDeck(EXAMPLE_DECK_SPEC, { template: await corporateDocx(), render: "never" })).rejects.toThrow();
  });
});

describe("Excel template", () => {
  it("takes theme, default font, header style, cell styles, table style and chart accents", async () => {
    const template = await harborXlsx();
    const spec = {
      ...EXAMPLE_WORKBOOK_SPEC,
      sheets: [
        ...EXAMPLE_WORKBOOK_SPEC.sheets,
        { name: "Notes", cells: [{ ref: "A1", value: "Item", role: "header" as const }, { ref: "B1", value: "Owner", role: "header" as const }, { ref: "A2", value: "Fees" }, { ref: "B2", value: "Ops" }] },
      ],
    };
    const built = await buildWorkbook(spec, { template, recalc: "never", evaluate: "never" });
    if (!built.ok) throw new Error(built.feedback);
    expect(built.package.issues).toEqual([]);
    expect(await part(built.bytes, "xl/theme/theme1.xml")).toBe(await part(template, "xl/theme/theme1.xml"));
    const styles = (await part(built.bytes, "xl/styles.xml"))!;
    expect(/<fonts count="\d+"><font>([\s\S]*?)<\/font>/.exec(styles)![1]).toContain('<name val="Verdana"/>');
    expect(styles).not.toMatch(/<name val="Arial"\/>/);
    expect(styles).toContain('<cellStyle name="Harbor Header"');
    // Header role cells: the template's green fill and white bold font.
    expect(styles).toMatch(/<fgColor theme="4"\/>/);
    const fills = [...(/<fills\b[\s\S]*?<\/fills>/.exec(styles)![0].matchAll(/<fill>[\s\S]*?<\/fill>/g))].map((m) => m[0]);
    // Our header band (the palette accent) is replaced by the template's header.
    const oldFill = fills.findIndex((f) => f.includes('rgb="FF1F3A5F"'));
    const cellXfs = /<cellXfs\b[\s\S]*?<\/cellXfs>/.exec(styles)![0];
    expect(oldFill).toBeGreaterThan(0);
    expect(cellXfs).not.toContain(`fillId="${oldFill}"`);
    expect(await part(built.bytes, "xl/tables/table1.xml")).toContain('name="TableStyleMedium7"');
    const chart = (await part(built.bytes, "xl/charts/chart1.xml"))!;
    expect(chart).toContain('<a:schemeClr val="accent1"/>');
    expect(chart).toContain('<a:schemeClr val="accent2"/>');
    expect(chart).toContain('<c:invertIfNegative val="0"/>');
    expect(built.template!.notes.join(" ")).toMatch(/Harbor Header/);
    // The template's data stays out.
    expect((await readText(built.bytes)).text).not.toMatch(/Northern Star|Vessel/);
    // The workbook now reads like the template.
    const look = extractStyle(built.bytes).workbook!;
    expect(look.defaultFont.name).toBe("Verdana");
    expect(look.cellStyles).toContain("Harbor Header");
  });

  it("gives the slices of a pie the theme colours of the template", async () => {
    const spec = {
      title: "Shares",
      sheets: [
        {
          name: "Data",
          cells: [1, 2, 3].flatMap((n) => [{ ref: `A${n}`, value: `Part ${n}` }, { ref: `B${n}`, value: n * 10 }]),
          charts: [{ type: "pie" as const, title: "Shares", anchor: "D1", categories: "A1:A3", series: [{ name: "Share", values: "B1:B3" }] }],
        },
      ],
    };
    const plain = await buildWorkbook(spec, { recalc: "never", evaluate: "never" });
    const branded = await buildWorkbook(spec, { template: await harborXlsx(), recalc: "never", evaluate: "never" });
    if (!plain.ok || !branded.ok) throw new Error("build failed");
    expect((await part(plain.bytes, "xl/charts/chart1.xml"))!.split("<c:dPt>")).toHaveLength(4);
    expect(await part(branded.bytes, "xl/charts/chart1.xml")).not.toContain("<c:dPt>");
  });
});

describe("renders with LibreOffice", () => {
  const tools = findOfficeTools();
  it.skipIf(!tools)("templated files open and render", async () => {
    const doc = await buildDocument(EXAMPLE_DOCUMENT_SPEC, { template: await corporateDocx() });
    const deck = await buildDeck(EXAMPLE_DECK_SPEC as DeckSpecInput, { template: await darkPptx(), render: "always", dpi: 40 });
    const book = await buildWorkbook(EXAMPLE_WORKBOOK_SPEC, { template: await harborXlsx(), recalc: "always" });
    if (!doc.ok || !deck.ok || !book.ok) throw new Error("build failed");
    expect(deck.slides).toHaveLength(EXAMPLE_DECK_SPEC.slides.length);
    expect((await renderToPngs(doc.bytes, "docx", { tools: tools!, dpi: 40 })).pages.length).toBeGreaterThanOrEqual(1);
    expect(book.recalculated).toBe(true);
    expect((await renderToPngs(book.bytes, "xlsx", { tools: tools!, dpi: 40 })).pages.length).toBeGreaterThanOrEqual(1);
  }, 240_000);
});

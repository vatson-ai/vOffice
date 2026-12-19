// Office file scorecard: every brief's hand-written spec goes through the
// pipeline the eve tools use (parse, compile, recalculate, render with
// LibreOffice, scan the PDF with Poppler). No model is called.

import { mkdir, readFile, writeFile } from "node:fs/promises";
import { dirname, join, relative, sep } from "node:path";

import {
  buildDocument,
  deckTexts,
  lookAndFixDeck,
  lookAndFixWorkbook,
  workbookTexts,
  type ReviewFinding,
} from "@vatsonai/office-compile";
import {
  bodyGaps,
  DECK_BODY_BAND_IN,
  deckTextBoxes,
  detachedPieLegends,
  findOfficeTools,
  flatLineCharts,
  nearEmptyPages,
  OFF_CENTRE_MAX_IN,
  pdfWords,
  hostRunner,
  previewFile,
  renderToPngs,
  scanDeckLayout,
  scanWorkbookLayout,
  workbookTextCells,
  type OfficeTools,
  type PdfPage,
} from "@vatsonai/office-render";
import { parseDeckSpec, parseDocumentSpec, parseWorkbookSpec, proseStats, type ProseStats, type StyleText } from "@vatsonai/office-spec";
import JSZip from "jszip";

import { toBaseline, worseThan, type Baseline } from "./baseline.ts";
import { BRIEFS, type Brief } from "./briefs.ts";
import { SEEDED, type SeededBrief } from "./seeded.ts";
import { documentTexts, wordStructure, type WordStructure } from "./word.ts";

export interface BriefScore {
  id: string;
  format: Brief["format"];
  locale: string;
  valid: boolean;
  formulas: number | null;
  formulaErrors: number | null;
  charts: number;
  expectCharts: number;
  chartCacheIssues: number | null;
  chartBindingIssues: number | null;
  printColumnSplits: number | null;
  printChartSplits: number | null;
  /** Compiler findings that say a text does not fit its box. */
  overflow: number;
  /** Decks and documents: words (5+ letters) never drawn whole, so broken across lines or cut. */
  brokenWords: string[];
  /** Decks: words drawn outside their shape. */
  offBox: string[];
  /** Workbooks: text-cell words clipped at the cell edge, and numbers printed as ###. */
  clipped: string[];
  hashes: number | null;
  /** Language tags in the package that are not the brief's locale. */
  foreignLang: string[];
  flatLines: number;
  pieLegendGaps: number;
  /** Decks: stat and timeline slides whose group sits off the body's centre. */
  offCentre: string[];
  /** Documents: heading styles and Word numbering. */
  word: WordStructure | null;
  prose: ProseStats | null;
  pages: number;
  scannedPages: number | null;
  officeFile: string | null;
  previews: string[];
  sparsePages: number[];
  gate: "pass" | "fail";
  why: string[];
}

const CHART_PART = /^(xl\/charts|ppt\/charts|ppt\/slides\/charts)\/chart\d+\.xml$/;
const LANG_TAG = /(?<![:\w])lang="([^"]*)"|<c:lang\s+val="([^"]*)"|<w:lang\b[^>]*\bw:val="([^"]*)"/g;
const REVIEW_DPI = 150;
const CENTRED_KINDS = new Set(["stat", "timeline"]);
const TITLE_PATH = /^(title|sheets\[\d+\]\.name)$|\.title$|\.heading$/;
const ITEM_PATH = /\.(bullets|items)\[\d+\]$/;

async function countCharts(zip: JSZip): Promise<number> {
  return Object.keys(zip.files).filter((p) => CHART_PART.test(p)).length;
}

/** Language tags in any XML part that differ from `expected`, as "tag xN". */
async function foreignLangTags(zip: JSZip, expected: string): Promise<string[]> {
  const counts = new Map<string, number>();
  for (const [path, file] of Object.entries(zip.files)) {
    if (file.dir || !/\.xml$/.test(path)) continue;
    const xml = await file.async("string");
    for (const m of xml.matchAll(LANG_TAG)) {
      const tag = m[1] ?? m[2] ?? m[3] ?? "";
      if (tag.toLowerCase() !== expected.toLowerCase()) counts.set(tag, (counts.get(tag) ?? 0) + 1);
    }
  }
  return [...counts].sort((a, b) => b[1] - a[1]).map(([tag, n]) => `${tag || "(empty)"} x${n}`);
}

/** Words of 5+ letters in `texts` that never appear whole among the rendered words. */
function brokenDocumentWords(texts: readonly [string, string][], pages: readonly PdfPage[]): string[] {
  const tokens = (s: string) => s.split(/[^\p{L}\p{N}]+/u).filter(Boolean);
  const drawn = new Set(pages.flatMap((p) => p.words.flatMap((w) => tokens(w.text))));
  const missing = new Set<string>();
  for (const [, text] of texts) for (const t of tokens(text)) if (t.length >= 5 && /\p{L}/u.test(t) && !drawn.has(t)) missing.add(t);
  return [...missing];
}

function prose(texts: StyleText[], lang: string): ProseStats {
  return proseStats(texts, { lang, isTitle: (p) => TITLE_PATH.test(p), isItem: (p) => ITEM_PATH.test(p) });
}

const fits = (findings: readonly ReviewFinding[]) => findings.filter((f) => /does not fit/.test(f.message)).length;

export async function scoreBrief(brief: Brief, tools: OfficeTools, pngDir?: string, filesDir?: string): Promise<BriefScore> {
  const why: string[] = [];
  const score: BriefScore = {
    id: brief.id,
    format: brief.format,
    locale: "",
    valid: false,
    formulas: null,
    formulaErrors: null,
    charts: 0,
    expectCharts: brief.expectCharts,
    chartCacheIssues: null,
    chartBindingIssues: null,
    printColumnSplits: null,
    printChartSplits: null,
    overflow: 0,
    brokenWords: [],
    offBox: [],
    clipped: [],
    hashes: null,
    foreignLang: [],
    flatLines: 0,
    pieLegendGaps: 0,
    offCentre: [],
    word: null,
    prose: null,
    pages: 0,
    scannedPages: null,
    officeFile: null,
    previews: [],
    sparsePages: [],
    gate: "fail",
    why,
  };

  let bytes: Uint8Array | null = null;
  let kind: "xlsx" | "pptx" | "docx";
  if (brief.format === "workbook") {
    kind = "xlsx";
    const parsed = parseWorkbookSpec(brief.spec);
    score.locale = parsed.ok ? parsed.spec.locale : "";
    const run = await lookAndFixWorkbook(brief.spec, { tools, recalc: "always", maxRounds: 0 });
    const r = run.result;
    score.overflow = fits(run.findings);
    if (r.ok) {
      bytes = r.bytes;
      score.valid = r.package.ok;
      score.formulas = r.formulaCount;
      score.formulaErrors = 0;
    } else if (r.stage === "formulas") {
      bytes = r.bytes;
      score.valid = true;
      score.formulaErrors = r.errors.length;
    }
    if (parsed.ok) score.prose = prose(workbookTexts(parsed.spec), parsed.spec.locale);
  } else if (brief.format === "deck") {
    kind = "pptx";
    const parsed = parseDeckSpec(brief.spec);
    score.locale = parsed.ok ? parsed.spec.lang : "";
    const run = await lookAndFixDeck(brief.spec, { tools, render: "never", maxRounds: 0 });
    score.overflow = fits(run.findings);
    if (run.result.ok) {
      bytes = run.result.bytes;
      score.valid = run.result.package.ok;
    }
    if (parsed.ok) score.prose = prose(deckTexts(parsed.spec), parsed.spec.lang);
  } else {
    kind = "docx";
    const built = await buildDocument(brief.spec);
    if (built.ok) {
      bytes = built.bytes;
      score.valid = built.package.ok;
      score.locale = built.spec.lang;
      score.word = await wordStructure(bytes, built.spec);
      score.prose = prose(documentTexts(built.spec), built.spec.lang);
    }
  }

  if (!bytes) {
    why.push("spec rejected");
    return score;
  }
  const zip = await JSZip.loadAsync(bytes);
  score.charts = await countCharts(zip);
  if (kind === "xlsx") {
    const { findings } = await previewFile(bytes, { kind });
    score.chartCacheIssues = findings.filter((f) => f.id === "chart-cache-mismatch").length;
    score.chartBindingIssues = findings.filter((f) => f.id === "chart-binding-broken").length;
    const printed = await previewFile(bytes, { kind, runner: hostRunner() });
    if (printed.printCoverage) {
      score.printColumnSplits = printed.findings.filter((f) => f.id === "print-columns-split").length;
      score.printChartSplits = printed.findings.filter((f) => f.id === "chart-split").length;
    } else why.push(`print coverage not measured: ${printed.levelNote ?? "no render"}`);
  }
  score.foreignLang = await foreignLangTags(zip, score.locale);
  score.flatLines = (await flatLineCharts(bytes)).length;
  score.pieLegendGaps = kind === "pptx" ? (await detachedPieLegends(bytes)).length : 0;

  try {
    if (filesDir) {
      await mkdir(filesDir, { recursive: true });
      const path = join(filesDir, `${brief.id}.${kind}`);
      await writeFile(path, bytes);
      score.officeFile = path;
    }
    const out = await renderToPngs(bytes, kind, { tools, locale: score.locale, dpi: REVIEW_DPI });
    score.pages = out.pages.length;
    if (pngDir && out.pages.length) {
      await mkdir(pngDir, { recursive: true });
      const paths = out.pages.map((_, i) => join(pngDir, `${brief.id}-${i + 1}.png`));
      await Promise.all(out.pages.map((png, i) => writeFile(paths[i]!, png)));
      score.previews = paths;
    }
    const pages = await pdfWords(out.pdf, tools);
    if (pages.length !== score.pages) why.push(`${pages.length} PDF pages scanned for ${score.pages} PNGs`);
    if (kind === "pptx") {
      const layout = scanDeckLayout(await deckTextBoxes(bytes), pages);
      score.brokenWords = layout.brokenWords.map((w) => `${w.slide}:${w.word}`);
      score.offBox = layout.offBox.map((w) => `${w.slide}:${w.word}`);
      const slides = brief.format === "deck" ? (brief.spec.slides ?? []) : [];
      slides.forEach((slide, i) => {
        const page = pages[i];
        const gaps = CENTRED_KINDS.has(slide.kind) && page ? bodyGaps(page, DECK_BODY_BAND_IN.top, DECK_BODY_BAND_IN.bottom) : null;
        if (gaps && Math.abs(gaps.bottomIn - gaps.topIn) > OFF_CENTRE_MAX_IN) score.offCentre.push(`${i + 1}: ${gaps.topIn}/${gaps.bottomIn} in`);
      });
      if (score.pages !== slides.length) why.push(`${score.pages} pages for ${slides.length} slides`);
    } else if (kind === "xlsx") {
      const layout = scanWorkbookLayout(await workbookTextCells(bytes), pages);
      score.clipped = layout.clipped.map((c) => `${c.sheet}!${c.ref}:${c.word}`);
      score.hashes = layout.hashes;
    } else if (brief.format === "document") {
      const parsed = parseDocumentSpec(brief.spec);
      if (parsed.ok) score.brokenWords = brokenDocumentWords(documentTexts(parsed.spec), pages);
      score.sparsePages = nearEmptyPages(pages).map((i) => i + 1);
    }
    score.scannedPages = pages.length;
  } catch (e) {
    why.push(`render evidence failed: ${e instanceof Error ? e.message.split("\n")[0] : String(e)}`);
  }

  if (!score.valid) why.push("package invalid");
  if (score.formulaErrors) why.push(`${score.formulaErrors} formula errors`);
  if (score.charts < brief.expectCharts) why.push(`${score.charts}/${brief.expectCharts} native charts`);
  if (score.chartCacheIssues) why.push(`${score.chartCacheIssues} workbook chart series with stale or missing cached points`);
  if (score.chartBindingIssues) why.push(`${score.chartBindingIssues} broken workbook chart series bindings`);
  if (score.printColumnSplits) why.push(`${score.printColumnSplits} sheets print their columns across pages`);
  if (score.printChartSplits) why.push(`${score.printChartSplits} workbook charts cut across printed pages`);
  if (score.pages === 0) why.push("no rendered pages");
  if (score.overflow) why.push(`${score.overflow} texts do not fit`);
  if (score.brokenWords.length) why.push(`broken words: ${score.brokenWords.slice(0, 4).join(", ")}`);
  if (score.offBox.length) why.push(`text outside its box: ${score.offBox.slice(0, 4).join(", ")}`);
  if (score.clipped.length) why.push(`clipped: ${score.clipped.slice(0, 4).join(", ")}`);
  if (score.hashes) why.push(`${score.hashes} cells print as ###`);
  if (score.foreignLang.length) why.push(`language tags not ${score.locale}: ${score.foreignLang.slice(0, 3).join(", ")}`);
  if (score.flatLines) why.push(`${score.flatLines} flat line charts`);
  if (score.pieLegendGaps) why.push(`${score.pieLegendGaps} pie legends far from the pie`);
  if (score.offCentre.length) why.push(`off-centre groups: ${score.offCentre.join(", ")}`);
  const w = score.word;
  if (w) {
    if (w.styledHeadings < w.headings) why.push(`${w.styledHeadings}/${w.headings} headings use a heading style`);
    if (w.numbered.number < w.listItems.number) why.push(`${w.numbered.number}/${w.listItems.number} numbered items use Word numbering`);
    if (w.numbered.bullet < w.listItems.bullet) why.push(`${w.numbered.bullet}/${w.listItems.bullet} bullets use Word numbering`);
    if (w.typedMarkers) why.push(`${w.typedMarkers} paragraphs start with a typed list marker`);
  }
  score.gate = why.length === 0 ? "pass" : "fail";
  return score;
}

const n0 = (xs: readonly unknown[]) => String(xs.length);

export function scorecardMarkdown(rows: readonly BriefScore[], reportDir = ".", seeded: readonly SeededBrief[] = []): string {
  const head = [
    "# Office scorecard",
    "",
    "Hand-written fixtures compiled and rendered with LibreOffice. The automated gate covers package checks and selected rendered text and geometry signals. Full visual review requires a reviewer.",
    "",
    "| Brief | Format | Locale | Valid file | Formulas (errors) | Native charts | Chart cache / binding issues | Print column / chart splits | Text that does not fit | Broken words / off box | Clipped / ### | Language tags | Flat lines / pie gaps / off-centre | Headings / numbering | Weak prose per 1,000 words | Automated gate |",
    "|---|---|---|---|---|---|---|---|---|---|---|---|---|---|---|---|",
  ];
  const body = rows.map((r) => {
    const w = r.word;
    const cells = [
      r.id,
      r.format,
      r.locale,
      r.valid ? "yes" : "no",
      r.formulas === null && r.formulaErrors === null ? "-" : `${r.formulas ?? "-"} (${r.formulaErrors ?? "-"})`,
      `${r.charts}/${r.expectCharts}`,
      r.chartCacheIssues === null ? "-" : `${r.chartCacheIssues} / ${r.chartBindingIssues}`,
      r.printColumnSplits === null ? "-" : `${r.printColumnSplits} / ${r.printChartSplits}`,
      String(r.overflow),
      r.format === "workbook" ? "-" : `${n0(r.brokenWords)} / ${r.format === "deck" ? n0(r.offBox) : "-"}`,
      r.format === "workbook" ? `${n0(r.clipped)} / ${r.hashes ?? "-"}` : "-",
      r.foreignLang.length ? r.foreignLang.join(", ") : "all match",
      `${r.flatLines} / ${r.format === "deck" ? r.pieLegendGaps : "-"} / ${r.format === "deck" ? n0(r.offCentre) : "-"}`,
      w ? `${w.styledHeadings}/${w.headings} / ${w.numbered.number + w.numbered.bullet}/${w.listItems.number + w.listItems.bullet}` : "-",
      r.prose ? `${r.prose.per1000} (${r.prose.words} words)` : "-",
      r.gate === "pass" ? "pass" : `FAIL: ${r.why.join("; ")}`,
    ];
    return `| ${cells.join(" | ")} |`;
  });
  const link = (label: string, path: string) => {
    const target = relative(reportDir, path).split(sep).map(encodeURIComponent).join("/");
    return `[${label}](${target})`;
  };
  const coverage = rows.map((row) => {
    const previews = row.previews.map((path, i) => link(String(i + 1), path));
    const file = row.officeFile ? link(row.officeFile.split(sep).at(-1)!, row.officeFile) : "—";
    return `| ${row.id} | ${row.pages} | ${row.scannedPages ?? "incomplete"} | ${previews.join(", ") || "—"} | ${file} | ${row.sparsePages.join(", ") || "—"} |`;
  });
  const review = seeded.flatMap((brief) => ("visualReview" in brief ? [`- **${brief.id}** — ${brief.visualReview}`] : []));
  return [
    ...head,
    ...body,
    "",
    "## Render coverage and visual review",
    "",
    `All PDF pages are rendered at ${REVIEW_DPI} DPI and cross-checked against the PDF text scan. Workbook pages reflect LibreOffice print pagination. Use \`--pngs\` to save the previews and \`--files\` to save the editable inputs to the renderer.`,
    "",
    "Sparse Word pages flag low text coverage for review. A reviewer determines whether whitespace is intentional and checks type size and alignment.",
    "",
    "| Brief | PNG pages rendered | PDF pages scanned | Saved PNGs | Editable file | Sparse Word pages |",
    "|---|---|---|---|---|---|",
    ...coverage,
    ...(review.length ? ["", "### Seeded visual defects to inspect", "", ...review] : []),
  ].join("\n");
}

async function main() {
  const args = process.argv.slice(2);
  const flag = (name: string) => {
    const i = args.indexOf(name);
    return i >= 0 ? args[i + 1] : undefined;
  };
  const tools = findOfficeTools();
  if (!tools) {
    console.error("scorecard: LibreOffice (soffice) and Poppler (pdftoppm, pdftotext) are needed; set OFFICE_SOFFICE_PATH / OFFICE_PDFTOPPM_PATH if they are installed elsewhere.");
    process.exit(2);
  }
  const only = flag("--only")?.split(",");
  const seeded = args.includes("--seeded") ? SEEDED.filter((brief) => !only || only.includes(brief.id)) : [];
  const selected = args.includes("--seeded") ? seeded : BRIEFS.filter((brief) => !only || only.includes(brief.id));
  if (!selected.length) {
    console.error("scorecard: no matching briefs");
    process.exit(2);
  }
  const out = flag("--out");
  const pngDir = flag("--pngs");
  const filesDir = flag("--files");
  const rows: BriefScore[] = [];
  for (const brief of selected) rows.push(await scoreBrief(brief, tools, pngDir, filesDir));
  const table = scorecardMarkdown(rows, out ? dirname(out) : ".", seeded);
  console.log(table);
  if (out) await writeFile(out, `${table}\n`);
  const passed = rows.filter((r) => r.gate === "pass").length;
  console.log(`\n${passed}/${rows.length} briefs pass the automated gate.`);
  const unexpected = seeded.filter((brief, i) => {
    const row = rows[i]!;
    if (row.pages === 0 || row.scannedPages !== row.pages) return true;
    if ("expectedFailure" in brief) return !row.why.some((reason) => brief.expectedFailure.test(reason));
    if (row.gate !== "pass") return true;
    return brief.expectedPages !== undefined &&
      (row.pages !== brief.expectedPages || !row.sparsePages.includes(brief.expectedSparsePage));
  });
  if (unexpected.length) {
    console.error(`Unexpected seeded results: ${unexpected.map((brief) => brief.id).join(", ")}`);
    process.exitCode = 3;
    return;
  }
  const baselineFile = flag("--baseline");
  let worse: string[] = [];
  if (baselineFile) {
    const now = toBaseline(rows);
    if (args.includes("--write-baseline")) {
      await writeFile(baselineFile, `${JSON.stringify(now, null, 2)}\n`);
      console.log(`Saved ${baselineFile}.`);
    } else {
      const saved = JSON.parse(await readFile(baselineFile, "utf8")) as Baseline;
      worse = worseThan(only ? Object.fromEntries(Object.entries(saved).filter(([id]) => only.includes(id))) : saved, now);
      console.log(worse.length ? `Worse than the baseline:\n${worse.map((w) => `- ${w}`).join("\n")}` : "No brief is worse than the baseline.");
    }
  }
  process.exitCode = passed === rows.length && worse.length === 0 ? 0 : 1;
}

await main();

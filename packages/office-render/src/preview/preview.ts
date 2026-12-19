import { exec } from "node:child_process";
import { mkdir, readFile, writeFile } from "node:fs/promises";
import { dirname } from "node:path";
import type { PreviewDraft } from "./common";
import { previewDeck, type DeckModel } from "./deck";
import { previewDocument } from "./document";
import { drawDeck } from "./draw";
import { MEASURED_IDS, renderedFindings, renderInRunner } from "./rendered";
import { PREVIEW_DEFAULTS, type PreviewFinding, type PreviewImageCoverage, type PreviewKind, type PreviewOptions, type PreviewResult, type PreviewRunner } from "./types";
import { previewWorkbook, type WorkbookModel } from "./workbook";
import { measurePrint, printOutline } from "./print";
import { documentSvgs, rasterisePages, sheetSvg } from "./draw-sheets";
import type { DocModel } from "./document";
import JSZip from "jszip";
import { zipProblem } from "../zip-guard";

/** Layout findings no edit op can fix on someone else's file (column widths, page flow, design choices). */
export const LAYOUT_ONLY_IDS: ReadonlySet<string> = new Set([
  "cell-clipped",
  "number-hash",
  "word-break",
  "table-too-wide",
  "table-split",
  "near-empty",
  "lonely-last-page",
  "heading-alone",
  "page-spill",
  "unbalanced-columns",
  "off-centre",
  "rule-clearance",
  "sparse-slide",
  "single-element",
  "monotone-deck",
  "pale-header",
  "table-no-total",
  "money-no-currency",
  "font-unknown",
  "print-columns-split",
  "chart-split",
]);

/** "given" when the package names the program that saved it in docProps/app.xml; the create tools leave that out. */
export async function fileOrigin(bytes: Uint8Array): Promise<"made" | "given"> {
  try {
    const zip = await JSZip.loadAsync(bytes);
    const app = (await zip.file("docProps/app.xml")?.async("string")) ?? "";
    return /<(?:\w+:)?Application>\s*[^<\s]/.test(app) ? "given" : "made";
  } catch {
    return "made";
  }
}

/** On a given file, layout findings that no edit can fix become info. */
export function forOrigin(findings: PreviewFinding[], origin: "made" | "given"): PreviewFinding[] {
  if (origin === "made") return findings;
  return findings
    .map((f) => (LAYOUT_ONLY_IDS.has(f.id) && f.severity !== "info" ? { ...f, severity: "info" as const } : f))
    .sort((a, b) => SEVERITY[a.severity] - SEVERITY[b.severity]);
}

/** The kind from the package's parts: a .pptx has `ppt/`, an .xlsx `xl/`, a .docx `word/`. */
export function sniffKind(bytes: Uint8Array): PreviewKind | null {
  if (bytes[0] !== 0x50 || bytes[1] !== 0x4b) return null;
  // Part names sit in the local headers and the central directory at the end.
  const names = new TextDecoder("latin1").decode(bytes);
  if (names.includes("ppt/presentation.xml")) return "pptx";
  if (names.includes("xl/workbook.xml")) return "xlsx";
  if (names.includes("word/document.xml")) return "docx";
  return null;
}

/** "1-3,5" -> [1, 2, 3, 5] within 1..count; empty or invalid gives the first pages. */
export function parsePages(pages: string | undefined, count: number, max: number): number[] {
  const out = new Set<number>();
  for (const part of (pages ?? "").split(",")) {
    const m = /^\s*(\d+)\s*(?:-\s*(\d+))?\s*$/.exec(part);
    if (!m) continue;
    const a = Number(m[1]);
    const b = m[2] ? Number(m[2]) : a;
    const end = Math.min(count, Math.max(a, b));
    for (let p = Math.max(1, Math.min(a, b)); p <= end && out.size < max; p++) out.add(p);
  }
  if (!out.size) for (let p = 1; p <= Math.min(count, max); p++) out.add(p);
  return [...out].slice(0, max);
}

function imageCoverage(unit: PreviewImageCoverage["unit"], total: number, level: PreviewResult["level"], pages: readonly { page: number }[], batchSize: number): PreviewImageCoverage {
  const returned = new Set(pages.map(({ page }) => page));
  const omitted = total - returned.size;
  const basis = level === 2 ? "libreoffice" : level === 1.5 || unit === "page" ? "approximate" : "file";
  if (!returned.size || !omitted) return { unit, total, basis, omitted };
  const firstReturned = Math.min(...returned);
  let first = firstReturned;
  while (returned.has(first)) first++;
  if (first > total) return { unit, total, basis, omitted };
  let last = first;
  while (last < total && last - first + 1 < batchSize && !returned.has(last + 1)) last++;
  return { unit, total, basis, omitted, nextPages: first === last ? String(first) : `${first}-${last}` };
}

const SEVERITY = { error: 0, warning: 1, info: 2 } as const;

/** Level 2 replaces the level 1 estimates it measures; repeats are dropped; errors first. */
export function mergePreviewFindings(kind: PreviewKind, level1: readonly PreviewFinding[], level2: readonly PreviewFinding[] | null): PreviewFinding[] {
  const replaced = new Set(level2 ? MEASURED_IDS[kind] : []);
  const seen = new Set<string>();
  const out: PreviewFinding[] = [];
  for (const f of [...(level2 ?? []), ...level1.filter((f) => !replaced.has(f.id))]) {
    const key = `${f.id}\u0000${f.location}\u0000${f.message}`;
    if (seen.has(key)) continue;
    seen.add(key);
    out.push(f);
  }
  return out.sort((a, b) => SEVERITY[a.severity] - SEVERITY[b.severity]);
}

/**
 * Looks at a finished Office file and reports what a reader would notice.
 * Level 1 always runs (pure JavaScript, the file's own bytes). Level 2 runs
 * when `runner` has LibreOffice and Poppler. Level 1.5 draws deck slides
 * without LibreOffice when images are asked for.
 */
export async function previewFile(bytes: Uint8Array, opts: PreviewOptions = {}): Promise<PreviewResult> {
  if (bytes[0] === 0xd0 && bytes[1] === 0xcf && bytes[2] === 0x11 && bytes[3] === 0xe0) {
    throw new Error("This is a password-protected or legacy binary Office file (.doc, .xls, .ppt); preview reads only .docx, .xlsx and .pptx.");
  }
  const problem = bytes[0] === 0x50 && bytes[1] === 0x4b ? zipProblem(bytes) : null;
  if (problem) throw new Error(`Cannot preview this file: ${problem}.`);
  const kind = opts.kind ?? sniffKind(bytes);
  if (!kind) {
    if (new TextDecoder("latin1").decode(bytes.subarray(0, 200)).includes("application/vnd.oasis.opendocument")) {
      throw new Error("This is an OpenDocument file (.odt, .ods, .odp); preview reads only .docx, .xlsx and .pptx. Convert it first.");
    }
    throw new Error("Not a .pptx, .xlsx or .docx file.");
  }
  const timings: Record<string, number> = {};
  let t = Date.now();
  let draft: PreviewDraft;
  let deck: DeckModel | undefined;
  let book: WorkbookModel | undefined;
  let doc: DocModel | undefined;
  if (kind === "pptx") {
    const d = await previewDeck(bytes);
    deck = d.deck;
    draft = d;
  } else if (kind === "xlsx") {
    const w = await previewWorkbook(bytes);
    book = w.model;
    draft = w;
  } else {
    const d = await previewDocument(bytes);
    doc = d.doc;
    draft = d;
  }
  timings.measure = Date.now() - t;

  const maxImages = opts.maxImages ?? PREVIEW_DEFAULTS.maxImages;
  const maxImageBytes = opts.maxImageBytes ?? PREVIEW_DEFAULTS.maxImageBytes;
  const imageWidth = opts.imageWidth ?? PREVIEW_DEFAULTS.imageWidth;
  let level: PreviewResult["level"] = 1;
  let levelNote: string | undefined;
  let level2: PreviewFinding[] | null = null;
  let images: PreviewResult["images"] = [];
  let imagesOut: PreviewResult["images"] | undefined;
  let count = draft.count;
  let outline = draft.outline;
  let renderedCount: number | undefined;
  let drawnPageCount: number | undefined;
  let printCoverage: PreviewResult["printCoverage"];

  if (opts.runner) {
    t = Date.now();
    const rendered = await renderInRunner(bytes, kind, opts.runner, {
      path: opts.path,
      timeoutMs: opts.timeoutMs ?? PREVIEW_DEFAULTS.timeoutMs,
      // Pages are counted from the render, so ask for the range and let the render clamp it.
      imagePages: opts.images ? parsePages(opts.pages, 9_999, maxImages) : [],
      imageWidth,
      maxImageBytes,
    }).catch((e: unknown) => `the render failed (${e instanceof Error ? e.message.split("\n")[0] : String(e)})`);
    timings.render = Date.now() - t;
    if (typeof rendered === "string") levelNote = rendered;
    else {
      level = 2;
      renderedCount = rendered.pages.length;
      if (kind === "pptx" && renderedCount !== draft.count) {
        levelNote = `LibreOffice exported ${renderedCount} PDF pages for ${draft.count} slides; slide findings use file estimates`;
      } else {
        level2 = await renderedFindings(kind, bytes, rendered.pages, deck);
      }
      if (kind === "xlsx" && book) {
        t = Date.now();
        const print = await measurePrint(bytes, book, opts.runner, rendered.pages.length, opts.timeoutMs ?? PREVIEW_DEFAULTS.timeoutMs);
        timings.print = Date.now() - t;
        if (typeof print === "string") levelNote = print;
        else {
          level2 = [...(level2 ?? []), ...print.findings];
          printCoverage = print.coverage;
          outline = printOutline(outline, book, print.coverage);
        }
      }
      images = rendered.images;
      if (kind === "docx") {
        outline = [`LibreOffice render: ${rendered.pages.length} page${rendered.pages.length === 1 ? "" : "s"} (the level 1 estimate said ${draft.count}); the page outline below is the estimate.`, ...draft.outline.slice(1)];
        count = rendered.pages.length;
      }
    }
  } else levelNote = "no sandbox to run LibreOffice in";

  if (level === 1 && kind === "pptx" && deck && opts.images && opts.draw !== false) {
    t = Date.now();
    const drawn = await drawDeck(deck, { pages: parsePages(opts.pages, deck.slides.length, maxImages), width: imageWidth, maxBytes: maxImageBytes }).catch(() => null);
    timings.draw = Date.now() - t;
    if (drawn?.length) {
      level = 1.5;
      images = [...drawn];
      timings.drawPerSlide = drawn.msPerSlide ?? 0;
      levelNote = `${levelNote ?? "no LibreOffice"}; slides drawn with ${drawn.rasteriser} from the file's shapes (glyphs and chart styling approximate)`;
    }
  }
  if (level === 1 && kind === "xlsx" && book && opts.images && opts.draw !== false) {
    t = Date.now();
    const visible = book.sheets.map((sh, i) => ({ sh, n: i + 1 })).filter(({ sh }) => !sh.hidden);
    const wanted = new Set(parsePages(opts.pages, book.sheets.length, maxImages));
    const drawn = visible.filter(({ n }) => wanted.has(n)).map(({ sh, n }) => ({ n, d: sheetSvg(book!, sh) }));
    const images = await rasterisePages(
      drawn.map(({ n, d }) => ({ page: n, svg: d.svg, aspect: d.height / d.width })),
      { width: imageWidth, maxBytes: maxImageBytes },
    ).catch(() => null);
    timings.draw = Date.now() - t;
    if (images?.length) {
      level = 1.5;
      imagesOut = [...images];
      timings.drawPerPage = images.msPerPage ?? 0;
      const cut = drawn.filter(({ d }) => d.used.rows > d.shown.rows || d.used.cols > d.shown.cols).map(({ n, d }) => `sheet ${n} shows ${d.shown.rows} of ${d.used.rows} rows`);
      levelNote = `${levelNote ?? "no LibreOffice"}; sheets drawn from the file's cells with ${images.rasteriser} (values in their number formats, fills, borders, merges, frozen panes, simple charts; conditional formats and sparklines not drawn${cut.length ? `; ${cut.join(", ")}` : ""})`;
    }
  }
  if (level === 1 && kind === "docx" && doc && opts.images && opts.draw !== false) {
    t = Date.now();
    const svgs = documentSvgs(doc);
    drawnPageCount = svgs.length;
    const wanted = parsePages(opts.pages, svgs.length, maxImages);
    const images = await rasterisePages(
      wanted.map((p) => ({ page: p, svg: svgs[p - 1]!, aspect: doc!.pageH / doc!.pageW })),
      { width: imageWidth, maxBytes: maxImageBytes },
    ).catch(() => null);
    timings.draw = Date.now() - t;
    if (images?.length) {
      level = 1.5;
      imagesOut = [...images];
      timings.drawPerPage = images.msPerPage ?? 0;
      levelNote = `${levelNote ?? "no LibreOffice"}; pages drawn with ${images.rasteriser} from an approximate layout (line and page breaks are estimates; Word's differ a little; images are grey frames)`;
    }
  }
  if (imagesOut) images = imagesOut;
  const coverage = kind === "xlsx" ? {} : {
    imageCoverage: imageCoverage(
      kind === "pptx" && (renderedCount === undefined || renderedCount === count) ? "slide" : "page",
      renderedCount ?? drawnPageCount ?? count, level, images, maxImages,
    ),
  };
  const origin = await fileOrigin(bytes);
  return { kind, level, ...(levelNote ? { levelNote } : {}), count, origin, outline, findings: forOrigin(mergePreviewFindings(kind, draft.findings, level2), origin), images, ...coverage, ...(printCoverage ? { printCoverage } : {}), timings };
}

/** A runner on this machine (`sh`, local files), for use outside an eve sandbox. */
export function hostRunner(): PreviewRunner {
  return {
    run: ({ command, env, signal }) =>
      new Promise((resolve) => {
        exec(command, { shell: "/bin/sh", env: { ...process.env, ...env }, signal, maxBuffer: 64 << 20 }, (err, stdout, stderr) =>
          resolve({ exitCode: err ? (typeof err.code === "number" ? err.code : 1) : 0, stdout: String(stdout), stderr: String(stderr) }),
        );
      }),
    readBinaryFile: async ({ path }) => readFile(path).then((b) => new Uint8Array(b), () => null),
    writeBinaryFile: async ({ path, content }) => {
      await mkdir(dirname(path), { recursive: true });
      await writeFile(path, content);
    },
  };
}

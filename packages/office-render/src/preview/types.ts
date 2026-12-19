// Shared types of the file preview: what `previewFile` reports about a
// finished .pptx, .xlsx or .docx, read back from its bytes.

export type PreviewKind = "pptx" | "xlsx" | "docx";

/**
 * How the preview looked at the file:
 * - 1: measured from the file itself (the engine's text measurement), no render;
 * - 1.5: level 1 plus images drawn in JavaScript and WebAssembly (slides; sheets; document pages, approximate);
 * - 2: level 1 plus a LibreOffice render, measured with Poppler.
 */
export type PreviewLevel = 1 | 1.5 | 2;

export interface PreviewFinding {
  /** Stable id of the check, e.g. `text-overflow`. */
  id: string;
  /** `info` is context (placeholders, uncached formulas), not something to fix. */
  severity: "error" | "warning" | "info";
  /** Where, for a person: `slide 3`, `sheet "Plan"!B4`, `page 2`. */
  location: string;
  /** What is wrong, in one line. */
  message: string;
  /** How to fix it in the spec, in one line. */
  fix: string;
  /** Which level found it. */
  level: PreviewLevel;
}

export interface PreviewImage {
  /** 1-based slide or page number. */
  page: number;
  png: Uint8Array;
  width: number;
  height: number;
}

export interface PreviewImageCoverage {
  unit: "slide" | "page";
  total: number;
  basis: "file" | "approximate" | "libreoffice";
  omitted: number;
  nextPages?: string;
}

export interface PreviewPrintCoverage {
  sheet: string;
  pages: { page: number; range: string }[];
}

export interface PreviewResult {
  kind: PreviewKind;
  level: PreviewLevel;
  /** Why a higher level did not run, when it did not (no LibreOffice, a timeout). */
  levelNote?: string;
  /** Slides, pages (documents: estimated at level 1) or sheets. */
  count: number;
  /**
   * "made" when the file names no program that saved it (as the create tools
   * write files); "given" when it does (a file from Word, Excel, PowerPoint,
   * LibreOffice or another program, also after an edit). Layout findings on a
   * given file that no edit can fix come as info.
   */
  origin: "made" | "given";
  /** What is on each slide, page or sheet, as text. */
  outline: string[];
  findings: PreviewFinding[];
  images: PreviewImage[];
  imageCoverage?: PreviewImageCoverage;
  printCoverage?: PreviewPrintCoverage[];
  /** Milliseconds per stage, e.g. `{ measure: 40, render: 3100 }`. */
  timings: Record<string, number>;
}

/**
 * Where level 2 runs commands: an eve sandbox handle fits as it is; `hostRunner()`
 * runs them on this machine. Paths are the runner's own.
 */
export interface PreviewRunner {
  run(options: { command: string; env?: Record<string, string>; signal?: AbortSignal }): PromiseLike<{ exitCode: number; stdout: string; stderr: string }>;
  readBinaryFile(options: { path: string }): PromiseLike<Uint8Array | null>;
  writeBinaryFile(options: { path: string; content: Uint8Array }): PromiseLike<void>;
}

export interface PreviewOptions {
  /** Default: from the bytes. */
  kind?: PreviewKind;
  /** Slides or pages to return images for, e.g. "1-3" or "2,5". Default: the first ones, up to `maxImages`. */
  pages?: string;
  /** Return PNG images (level 2, or level 1.5 for decks). Default false. */
  images?: boolean;
  /** Runs LibreOffice and Poppler for level 2. Without one, level 2 is skipped. */
  runner?: PreviewRunner;
  /** The file's path inside the runner, when it is already there (an eve sandbox). Otherwise the bytes are written to a temp folder. */
  path?: string;
  /** Per external command. Default 90 s. */
  timeoutMs?: number;
  /** Image width in pixels. Default 1000. */
  imageWidth?: number;
  /** Most images returned. Default 6. */
  maxImages?: number;
  /** Most bytes of all images together. Default 1.5 MB. */
  maxImageBytes?: number;
  /** Level 1.5 slide images when level 2 cannot run. Default true. */
  draw?: boolean;
}

export const PREVIEW_DEFAULTS = {
  timeoutMs: 90_000,
  imageWidth: 1000,
  maxImages: 6,
  maxImageBytes: 1_500_000,
} as const;

// One Office file through every check: the package structure and semantic
// rules (validatePackage) and the ECMA-376 schemas (xsd.ts), including the
// workbooks embedded behind deck and document charts.

import { validatePackage, type OfficeKind, type PackageIssue } from "@vatsonai/office-render";
import JSZip from "jszip";

import { validateParts, type XsdIssue, type XsdPart } from "./xsd.ts";

export interface FileIssue {
  file: string;
  source: "package" | "schema" | "mce";
  severity: "error" | "warning";
  part?: string;
  code: string;
  detail: string;
}

/**
 * Schema messages that are a known gap between the ECMA-376 Transitional
 * schemas and what Office itself writes and reads. Each entry names why it is
 * not a defect in our output.
 */
export const SCHEMA_ALLOW: { part: RegExp; detail: RegExp; why: string }[] = [
  {
    part: /\.xml$/,
    detail: /buSzPct', attribute 'val': \[facet 'pattern'\] The value '\d+' is not accepted/,
    why: "Office writes and reads bullet size as an integer in thousandths of a percent (val=\"100000\"); the Transitional schema's pattern wants a '%' suffix. PowerPoint's own files use the integer form.",
  },
  {
    part: /(?:^|!)xl\/(?:sharedStrings|worksheets\/sheet\d+|comments\d+)\.xml$/,
    // Older libxml2 says "element t: ...", newer "Element '{ns}t', attribute ...".
    detail: /(?:element t: |\}t', ).*attribute '\{http:\/\/www\.w3\.org\/XML\/1998\/namespace\}space': The attribute .* is not allowed/,
    why: "Excel writes xml:space=\"preserve\" on <t> to keep leading and trailing spaces; the Transitional schema types <t> as a plain string with no attributes.",
  },
];

function allowed(i: XsdIssue): boolean {
  return SCHEMA_ALLOW.some((a) => a.part.test(i.part) && a.detail.test(i.detail));
}

export function kindOf(name: string): OfficeKind | null {
  const ext = name.toLowerCase().split(".").pop();
  return ext === "docx" || ext === "xlsx" || ext === "pptx" ? ext : null;
}

/** The XML parts of a package, and those of the Office files embedded in it, for the schema run. */
export async function xmlParts(label: string, bytes: Uint8Array): Promise<{ parts: XsdPart[]; embedded: { label: string; bytes: Uint8Array }[] }> {
  const zip = await JSZip.loadAsync(bytes);
  const parts: XsdPart[] = [];
  const embedded: { label: string; bytes: Uint8Array }[] = [];
  for (const [name, entry] of Object.entries(zip.files)) {
    if (entry.dir) continue;
    if (/\.(xml|rels)$/i.test(name)) parts.push({ label: `${label}!${name}`, xml: await entry.async("string") });
    else if (kindOf(name)) embedded.push({ label: `${label}!${name}`, bytes: await entry.async("uint8array") });
  }
  return { parts, embedded };
}

export interface CheckOptions {
  schemaDir: string | null;
  known: ReadonlySet<string>;
}

/** Every issue in the given files. Schema checks run batched across all files. */
export async function checkFiles(files: { label: string; bytes: Uint8Array }[], opts: CheckOptions): Promise<{ issues: FileIssue[]; parts: number; files: number }> {
  const issues: FileIssue[] = [];
  const allParts: XsdPart[] = [];
  let count = 0;
  const queue = [...files];
  while (queue.length) {
    const f = queue.shift()!;
    count++;
    const kind = kindOf(f.label);
    const report = await validatePackage(f.bytes, kind ?? undefined);
    for (const i of report.issues as PackageIssue[]) issues.push({ file: f.label, source: "package", severity: i.severity, part: i.part, code: i.code, detail: i.detail });
    if (report.issues.some((i) => i.code === "zip_unreadable")) continue;
    const { parts, embedded } = await xmlParts(f.label, f.bytes);
    allParts.push(...parts);
    queue.push(...embedded);
  }
  if (opts.schemaDir) {
    for (const i of await validateParts(allParts, opts.schemaDir, opts.known)) {
      if (i.kind === "no_schema" || allowed(i)) continue;
      const [file, part] = i.part.includes("!") ? [i.part.slice(0, i.part.lastIndexOf("!")), i.part.slice(i.part.lastIndexOf("!") + 1)] : [i.part, undefined];
      issues.push({ file, source: i.kind === "mce" ? "mce" : "schema", severity: "error", part, code: i.kind === "mce" ? "not_ignorable" : "schema", detail: i.detail });
    }
  }
  return { issues, parts: allParts.length, files: count };
}

import { createHash } from "node:crypto";
import { mkdirSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import JSZip from "jszip";

// Test setup for `pnpm validate:ooxml --tests`: with OOXML_DUMP_DIR set, every
// Office package a test zips (each compiler's post-pass ends in
// JSZip.generateAsync) is also written to that folder, named by its content
// hash, so the schema and semantic checks can run over every test output.
// The vitest configs load this file only when the variable is set.

const dir = process.env.OOXML_DUMP_DIR;
if (dir) {
  mkdirSync(dir, { recursive: true });
  const original = JSZip.prototype.generateAsync;
  const kinds: [string, string][] = [["word/document.xml", "docx"], ["xl/workbook.xml", "xlsx"], ["ppt/presentation.xml", "pptx"]];
  JSZip.prototype.generateAsync = async function (this: JSZip, options?: JSZip.JSZipGeneratorOptions) {
    const out = await original.call(this, options as JSZip.JSZipGeneratorOptions<"uint8array">);
    const kind = kinds.find(([main]) => this.file(main))?.[1];
    // Only files our own code zips: the writer libraries' drafts (zipped before
    // our post-passes run) and fixtures a test builds by hand are skipped.
    const ours = /[\\/]packages[\\/](?:office-\w+[\\/](?:src|dist)|eve-office[\\/]extension)[\\/]/.test(new Error().stack ?? "");
    if (kind && ours && out instanceof Uint8Array) {
      const name = createHash("sha256").update(out).digest("hex").slice(0, 16);
      writeFileSync(join(dir, `${name}.${kind}`), out);
    }
    return out;
  } as typeof original;
}

import { createHash } from "node:crypto";

import { attr, openZip, parseTree, readText, relationships } from "@vatsonai/office-read";

import { CAPTURE_DIR_ENV, readCapture, savedOutput } from "../../agent/lib/quality-capture";
import type { Brief } from "./briefs";
import { savedCoverage } from "./checks";

interface SavedGrade {
  items: string[];
  sha256?: string;
  size?: number;
}

export async function gradeSavedFile(brief: Brief, output: unknown, bytes: Uint8Array | null): Promise<SavedGrade> {
  const file = savedOutput(brief.tool, output);
  if (!file) return { items: ["Invalid saved file descriptor."] };
  if (!bytes?.length) return { items: ["No bytes read from the session's saved file."] };
  const sha256 = createHash("sha256").update(bytes).digest("hex");
  try {
    const read = await readText(bytes, { includeHidden: false });
    if (!file.filename.endsWith(`.${read.kind}`)) return { items: [`Expected ${file.filename}, read ${read.kind}.`], sha256, size: bytes.length };
    if (read.truncated) return { items: ["Saved file readback was truncated."], sha256, size: bytes.length };
    const items = savedCoverage(brief, read.text).items;
    if (read.kind !== "csv") {
      const zip = openZip(bytes);
      for (const part of zip.names) zip.text(part);
      if (brief.results && read.kind === "xlsx") {
        const values = formulaCaches(zip);
        for (const result of brief.results) {
          if (!result.values.some((wanted) => values.some((value) => Math.abs(value - wanted) <= result.tolerance))) {
            items.push(`no saved formula cache matches ${result.label} (${result.values[0]})`);
          }
        }
      }
    }
    return { items, sha256, size: bytes.length };
  } catch (error) {
    const reason = error instanceof Error ? error.message : String(error);
    return { items: [`Saved file could not be read: ${reason}`], sha256, size: bytes.length };
  }
}

function formulaCaches(zip: ReturnType<typeof openZip>): number[] {
  const workbook = zip.text("xl/workbook.xml") ?? "";
  const rels = relationships(zip.text("xl/_rels/workbook.xml.rels"), "xl/workbook.xml");
  const values: number[] = [];
  for (const [sheet] of workbook.matchAll(/<sheet\b[^>]*>/g)) {
    const state = attr(sheet, "state");
    if (state === "hidden" || state === "veryHidden") continue;
    const target = rels.get(attr(sheet, "r:id") ?? "")?.target;
    const xml = target ? zip.text(target) : null;
    if (!xml) continue;
    const rows = parseTree(xml).children[0]?.children.find((node) => node.name === "sheetData")?.children ?? [];
    for (const row of rows) {
      if (["1", "true"].includes(attr(row.tag, "hidden") ?? "")) continue;
      for (const cell of row.children) {
        const type = attr(cell.tag, "t");
        if (cell.name !== "c" || (type && type !== "n") || !cell.children.some((node) => node.name === "f")) continue;
        const raw = cell.children.find((node) => node.name === "v")?.text.trim();
        if (raw && Number.isFinite(Number(raw))) values.push(Number(raw));
      }
    }
  }
  return values;
}

export async function gradeCapturedFile(brief: Brief, sessionId: string, call: { callId: string; output?: unknown }): Promise<SavedGrade> {
  const dir = process.env[CAPTURE_DIR_ENV];
  if (!dir) return { items: ["Saved-file grading requires the local fixture-agent eval target."] };
  if (!savedOutput(brief.tool, call.output)) return { items: ["Invalid saved file descriptor."] };
  return gradeSavedFile(brief, call.output, await readCapture(dir, sessionId, call.callId));
}

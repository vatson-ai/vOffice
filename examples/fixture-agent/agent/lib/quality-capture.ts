import { randomUUID } from "node:crypto";
import { readFile, rename, writeFile } from "node:fs/promises";
import { basename, join } from "node:path";
import { setTimeout as delay } from "node:timers/promises";

const MAX_CAPTURE_BYTES = 25 * 1024 * 1024;

export const CAPTURE_DIR_ENV = "OFFICE_FIXTURE_QUALITY_CAPTURE_DIR";

const KINDS = {
  office__create_document: "docx",
  office__create_deck: "pptx",
  office__create_workbook: "xlsx",
  office__write_csv: "csv",
} as const;

interface FileLocation {
  path: string;
  filename: string;
}

export function savedOutput(tool: string, output: unknown): FileLocation | undefined {
  if (!Object.hasOwn(KINDS, tool)) return;
  const kind = KINDS[tool as keyof typeof KINDS];
  const result = output as { ok?: boolean; file?: Partial<FileLocation> & { size?: number } } | undefined;
  const file = result?.file;
  if (result?.ok !== true || !file || typeof file.path !== "string" || typeof file.filename !== "string") return;
  if (file.filename !== basename(file.filename) || !file.filename.endsWith(`.${kind}`)) return;
  if (typeof file.size !== "number" || !Number.isSafeInteger(file.size) || file.size <= 0 || file.size > MAX_CAPTURE_BYTES) return;
  return { path: file.path, filename: file.filename };
}

export async function collectCapture(stream: ReadableStream<Uint8Array>): Promise<Uint8Array> {
  let size = 0;
  const capped = stream.pipeThrough(new TransformStream<Uint8Array, Uint8Array>({
    transform(chunk, controller) {
      size += chunk.byteLength;
      if (size > MAX_CAPTURE_BYTES) throw new Error("Saved artifact exceeds the capture size limit.");
      controller.enqueue(chunk);
    },
  }));
  return new Uint8Array(await new Response(capped).arrayBuffer());
}

function capturePath(dir: string, sessionId: string, callId: string): string {
  return join(dir, `${Buffer.from(sessionId).toString("base64url")}.${Buffer.from(callId).toString("base64url")}.bin`);
}

export async function publishCapture(dir: string, sessionId: string, callId: string, bytes: Uint8Array): Promise<void> {
  const path = capturePath(dir, sessionId, callId);
  const temp = `${path}.${randomUUID()}.tmp`;
  await writeFile(temp, bytes, { flag: "wx", mode: 0o600 });
  await rename(temp, path);
}

export async function readCapture(dir: string, sessionId: string, callId: string, waitMs = 10_000): Promise<Uint8Array | null> {
  const path = capturePath(dir, sessionId, callId);
  const deadline = Date.now() + waitMs;
  for (;;) {
    try {
      return await readFile(path);
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code !== "ENOENT") throw error;
      const remaining = deadline - Date.now();
      if (remaining <= 0) return null;
      await delay(Math.min(remaining, 50));
    }
  }
}

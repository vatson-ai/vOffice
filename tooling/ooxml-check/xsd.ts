// Schema validation of OOXML parts against the ECMA-376 Transitional schemas,
// with libxml2's xmllint (MIT licence; preinstalled on macOS and on the CI
// image).
//
// Office files mix the standard's namespaces with later extension namespaces
// (w14, x14ac, a16 and so on) under the Markup Compatibility rules
// (ECMA-376 Part 3). Before a part meets the schema it is preprocessed the
// way a consumer that only knows the standard would: elements and attributes
// in an ignorable namespace are dropped, mc:AlternateContent keeps its first
// Choice the consumer understands or else its Fallback, and the mc: attributes
// go. An element or attribute in an unknown namespace that is NOT declared
// ignorable is reported: a strict consumer must refuse the part.

import { execFile } from "node:child_process";
import { mkdtemp, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { promisify } from "node:util";

const run = promisify(execFile);

const MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const XMLNS = "http://www.w3.org/2000/xmlns/";
const XML = "http://www.w3.org/XML/1998/namespace";
const XSI = "http://www.w3.org/2001/XMLSchema-instance";

/** Root element namespace (and local name) to the schema file that declares it. */
const ROOT_SCHEMA: Record<string, string> = {
  "http://schemas.openxmlformats.org/wordprocessingml/2006/main": "wml.xsd",
  "http://schemas.openxmlformats.org/spreadsheetml/2006/main": "sml.xsd",
  "http://schemas.openxmlformats.org/presentationml/2006/main": "pml.xsd",
  "http://schemas.openxmlformats.org/drawingml/2006/main": "dml-main.xsd",
  "http://schemas.openxmlformats.org/drawingml/2006/chart": "dml-chart.xsd",
  "http://schemas.openxmlformats.org/drawingml/2006/chartDrawing": "dml-chartDrawing.xsd",
  "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing": "dml-spreadsheetDrawing.xsd",
  "http://schemas.openxmlformats.org/drawingml/2006/diagram": "dml-diagram.xsd",
  "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties": "shared-documentPropertiesExtended.xsd",
  "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties": "shared-documentPropertiesCustom.xsd",
  "http://schemas.openxmlformats.org/officeDocument/2006/bibliography": "shared-bibliography.xsd",
  "http://schemas.openxmlformats.org/package/2006/metadata/core-properties": "opc-coreProperties.xsd",
  "http://schemas.openxmlformats.org/package/2006/relationships": "opc-relationships.xsd",
  "http://schemas.openxmlformats.org/package/2006/content-types": "opc-contentTypes.xsd",
};

export interface XsdIssue {
  part: string;
  /** "schema": the part breaks the schema; "mce": an unknown namespace that is not ignorable; "no_schema": nothing to check against. */
  kind: "schema" | "mce" | "no_schema";
  detail: string;
}

interface Attr {
  qname: string;
  value: string;
  raw: string;
}

const NAME = /[A-Za-z_][\w.-]*(?::[A-Za-z_][\w.-]*)?/.source;
const TOKEN = new RegExp(
  `<!--[\\s\\S]*?-->|<\\?[\\s\\S]*?\\?>|<!\\[CDATA\\[[\\s\\S]*?\\]\\]>|<!DOCTYPE[^>]*>|<(/?)(${NAME})((?:\\s+${NAME}\\s*=\\s*(?:"[^"]*"|'[^']*'))*)\\s*(/?)>|[^<]+`,
  "g",
);
const ATTR = new RegExp(`(${NAME})\\s*=\\s*("[^"]*"|'[^']*')`, "g");

function prefixOf(qname: string): string {
  const i = qname.indexOf(":");
  return i < 0 ? "" : qname.slice(0, i);
}

interface Frame {
  ns: Map<string, string>;
  ignorable: Set<string>;
  /** Dropping this element and its subtree. */
  drop: boolean;
  /** Inside mc:AlternateContent: whether a branch was already taken. */
  altTaken?: boolean;
  /** Element kept but its own tag not written (mc:Choice / mc:Fallback). */
  unwrap?: boolean;
  /** Inside an extension list entry (`<a:ext>`, `<p:ext>`, ...): kept verbatim, the schema takes any content there. */
  opaque?: boolean;
  name: string;
}

/**
 * The part as a standard-only consumer sees it, plus the markup-compatibility
 * violations found on the way. `known` is the set of namespaces the schemas cover.
 */
export function preprocessMce(xml: string, known: ReadonlySet<string>): { xml: string; violations: string[]; root: { ns: string; local: string } | null } {
  const understood = (uri: string) => known.has(uri) || uri === MC || uri === XML || uri === XSI || uri === XMLNS;
  const out: string[] = [];
  const violations: string[] = [];
  const stack: Frame[] = [{ ns: new Map([["xml", XML], ["xmlns", XMLNS]]), ignorable: new Set(), drop: false, name: "#root" }];
  let root: { ns: string; local: string } | null = null;

  for (const m of xml.matchAll(TOKEN)) {
    const top = stack[stack.length - 1]!;
    const [whole, close, qname, attrSource, selfClose] = m;
    if (!qname) {
      if (!top.drop) out.push(whole);
      continue;
    }
    if (close) {
      const frame = stack.pop()!;
      if (!frame.drop && !frame.unwrap) out.push(whole);
      continue;
    }
    if (top.opaque) {
      if (!top.drop) out.push(whole);
      if (!selfClose) stack.push({ ...top, name: qname });
      continue;
    }
    const attrs: Attr[] = [...(attrSource ?? "").matchAll(ATTR)].map((a) => ({ qname: a[1]!, value: a[2]!.slice(1, -1), raw: a[0] }));
    const ns = new Map(top.ns);
    for (const a of attrs) {
      if (a.qname === "xmlns") ns.set("", a.value);
      else if (a.qname.startsWith("xmlns:")) ns.set(a.qname.slice(6), a.value);
    }
    const ignorable = new Set(top.ignorable);
    const ignorableAttr = attrs.find((a) => ns.get(prefixOf(a.qname)) === MC && a.qname.endsWith(":Ignorable"));
    for (const p of ignorableAttr?.value.split(/\s+/).filter(Boolean) ?? []) {
      const uri = ns.get(p);
      if (uri) ignorable.add(uri);
    }
    const uri = ns.get(prefixOf(qname)) ?? "";
    const local = qname.slice(qname.indexOf(":") + 1);
    const frame: Frame = { ns, ignorable, drop: top.drop, name: qname };
    if (!root && !top.drop) root = { ns: uri, local };

    if (!frame.drop) {
      if (uri === MC) {
        if (local === "AlternateContent") {
          frame.unwrap = true;
          frame.altTaken = false;
        } else if ((local === "Choice" || local === "Fallback") && top.altTaken !== undefined) {
          const requires = attrs.find((a) => a.qname.endsWith(":Requires") || a.qname === "Requires")?.value.split(/\s+/).filter(Boolean) ?? [];
          const ok = local === "Fallback" || requires.every((p) => understood(ns.get(p) ?? ""));
          if (top.altTaken || !ok) frame.drop = true;
          else {
            top.altTaken = true;
            frame.unwrap = true;
          }
        } else {
          violations.push(`unexpected mc:${local}`);
          frame.drop = true;
        }
      } else if (!understood(uri)) {
        if (!ignorable.has(uri)) violations.push(`element ${qname} (${uri || "no namespace"}) is in a namespace that is neither standard nor declared ignorable`);
        frame.drop = true;
      }
    }

    if (!frame.drop && !frame.unwrap) {
      const kept = attrs.filter((a) => {
        if (a.qname === "xmlns" || a.qname.startsWith("xmlns:")) return true;
        const p = prefixOf(a.qname);
        if (!p) return true;
        const auri = ns.get(p) ?? "";
        if (auri === MC) return false;
        if (understood(auri)) return true;
        if (!ignorable.has(auri)) violations.push(`attribute ${a.qname} on ${qname} (${auri}) is in a namespace that is neither standard nor declared ignorable`);
        return false;
      });
      out.push(`<${qname}${kept.map((a) => ` ${a.raw}`).join("")}${selfClose ? "/" : ""}>`);
    }
    if (!frame.drop && local === "ext" && known.has(uri)) frame.opaque = true;
    if (!selfClose) stack.push(frame);
  }
  return { xml: out.join(""), violations, root };
}

export function schemaFor(root: { ns: string; local: string } | null): string | null {
  if (!root) return null;
  return ROOT_SCHEMA[root.ns] ?? null;
}

/** Parts whose root has no schema in ECMA-376 (legacy VML drawings, custom XML items). */
function skippable(part: string): boolean {
  return /\.vml$/i.test(part) || /^customXml\//.test(part);
}

export interface XsdPart {
  /** A label for reports: file plus part name. */
  label: string;
  xml: string;
}

/**
 * Validates many parts with one xmllint run per schema. Returns the issues;
 * an empty list means every part with a schema is valid.
 */
export async function validateParts(parts: readonly XsdPart[], schemaDir: string, known: ReadonlySet<string>): Promise<XsdIssue[]> {
  const issues: XsdIssue[] = [];
  const dir = await mkdtemp(join(tmpdir(), "ooxml-xsd-"));
  try {
    const bySchema = new Map<string, { file: string; label: string }[]>();
    let n = 0;
    for (const p of parts) {
      const part = p.label.split("!").pop()!;
      if (skippable(part)) continue;
      const pre = preprocessMce(p.xml, known);
      for (const v of pre.violations) issues.push({ part: p.label, kind: "mce", detail: v });
      const schema = schemaFor(pre.root);
      if (!schema) {
        issues.push({ part: p.label, kind: "no_schema", detail: `root ${pre.root ? `{${pre.root.ns}}${pre.root.local}` : "missing"}` });
        continue;
      }
      const file = join(dir, `${n++}.xml`);
      await writeFile(file, pre.xml);
      const list = bySchema.get(schema) ?? [];
      list.push({ file, label: p.label });
      bySchema.set(schema, list);
    }
    for (const [schema, files] of bySchema) {
      // xmllint takes many files at once; batches keep the command line short.
      for (let i = 0; i < files.length; i += 200) {
        const batch = files.slice(i, i + 200);
        const labels = new Map(batch.map((f) => [f.file, f.label]));
        let stderr = "";
        try {
          ({ stderr } = await run("xmllint", ["--noout", "--nonet", "--schema", join(schemaDir, schema), ...batch.map((f) => f.file)], { maxBuffer: 64 * 1024 * 1024 }));
        } catch (error) {
          const e = error as { stderr?: string; code?: unknown };
          if (typeof e.stderr !== "string") throw error;
          stderr = e.stderr;
        }
        for (const line of stderr.split("\n")) {
          if (!line || / validates$/.test(line) || / fails to validate$/.test(line)) continue;
          const m = /^(\S+?\.xml):(\d+): (.*)$/.exec(line);
          if (m && labels.has(m[1]!)) issues.push({ part: labels.get(m[1]!)!, kind: "schema", detail: m[3]!.replace(/Schemas validity error : /, "") });
          else if (/error/i.test(line)) issues.push({ part: schema, kind: "schema", detail: line });
        }
      }
    }
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
  return issues;
}

export async function hasXmllint(): Promise<boolean> {
  try {
    await run("xmllint", ["--version"]);
    return true;
  } catch {
    return false;
  }
}

// Summarises `eve eval --tag quality --json` output files as a markdown table:
// one row per brief: invented facts, marked placeholders, findings left in the
// last file, whether the model asked first, and pass or fail per check.
// Usage: node scripts/quality-summary.mjs <eval-output.json>...

import { readFileSync } from "node:fs";

const CHECKS = ["savedFile", "topics", "emDash", "sentenceCase", "inputs", "results", "placeholders", "coverage"];

for (const path of process.argv.slice(2)) {
  const raw = readFileSync(path, "utf8");
  const report = JSON.parse(raw.slice(raw.search(/^\{/m)));
  const results = report.results.filter((r) => r.id.startsWith("live/quality"));
  const model = [...new Set(results.flatMap((r) => r.result?.derived?.models ?? []))].join(", ") || "unknown model";
  const head = ["Brief", "Invented", "Placeholders", "Warnings left", "Asked", ...CHECKS, "Pass"];
  const lines = [`### ${model}`, "", `| ${head.join(" | ")} |`, `|${head.map(() => "---").join("|")}|`];
  let invented = 0;
  let warnings = 0;
  let passed = 0;
  for (const r of results) {
    const by = Object.fromEntries((r.assertions ?? []).filter((a) => a.key).map((a) => [a.key, a]));
    const logs = (r.result?.logs ?? []).join("\n");
    const id = /brief=(\S+)/.exec(logs)?.[1] ?? r.id.replace("live/quality/", "");
    const stat = (k) => new RegExp(`\\b${k}=(\\d+)`).exec(logs)?.[1] ?? "-";
    const n = by.invented?.metadata?.items?.length ?? (by.file?.passed ? 0 : "-");
    if (typeof n === "number") invented += n;
    const w = by.warnings?.metadata?.items?.length;
    if (typeof w === "number") warnings += w;
    if (r.verdict === "passed") passed++;
    const cell = (k) => (!by[k] ? "-" : by[k].passed ? "ok" : `fail (${by[k].metadata?.items?.length ?? "?"})`);
    const name = `${id}${by.file?.passed === false ? " (no file)" : ""}`;
    lines.push(`| ${[name, n, stat("placeholders"), w ?? "-", stat("asked"), ...CHECKS.map(cell), r.verdict === "passed" ? "yes" : "no"].join(" | ")} |`);
  }
  lines.push("", `${passed}/${results.length} briefs pass every check; ${invented} invented facts; ${warnings} findings left.`, "");
  console.log(lines.join("\n"));
}

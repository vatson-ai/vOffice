// Name check: no company or product name may appear in tracked files except
// the agreed places (package scope, repository URLs, the pack check's tarball prefix, the product name "<Brand> Office" shown to
// users, the GitHub organisation's display name in docs/repo-settings.md, the
// eve registry namespace and its host, the slug proposed for the official eve
// registry, and the MCP server's command name "<brand>-office-mcp"). The names are built from parts so this file does not match
// itself. Usage: node scripts/name-check.mjs

import { execFileSync } from "node:child_process";
import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";

import { REPO_URL } from "./repo-url.mjs";

const root = fileURLToPath(new URL("..", import.meta.url));
const names = ["clau" + "sis", "vat" + "son", "jog" + "ai"];
const banned = new RegExp(names.join("|"), "gi");

// Each allowed use, matched on the whole line; the name hits inside the match are cleared.
const allowed = [
  // The repository URL, from the one constant that names it (first, before the parts below clear its pieces).
  new RegExp(REPO_URL.replace(/^https:\/\//, "").replace(/[.*+?^${}()|[\]\\/]/g, "\\$&"), "gi"),
  new RegExp("@" + names[1] + "ai[/=:]", "gi"),
  // The same scope URL-encoded once or twice, as in an editor install link.
  new RegExp("%(25)?40" + names[1] + "ai%(25)?2F", "gi"),
  new RegExp("\\b(registry\\.)?" + names[1] + "\\.ai(/r/[^\\s`)'\"]*)?", "gi"),
  new RegExp("\\b" + names[1] + "-office\\b", "g"),
  new RegExp('"name": "' + names[1] + 'ai"', "g"),
  new RegExp("`" + names[1] + "ai-\\$\\{name\\}-`", "g"),
  new RegExp("\\bV" + names[1].slice(1) + " Office\\b", "g"),
  new RegExp('display name "' + names[1] + '\\.ai"', "g"),
  new RegExp("\\b" + names[1] + "-office-mcp\\b", "g"),
  // The MCP Registry name of the server, owned through the GitHub organisation.
  new RegExp('"mcpName": "io\\.github\\.' + names[1] + '-ai/office"', "g"),
];

const files = execFileSync("git", ["ls-files", "--cached", "--others", "--exclude-standard"], { cwd: root, encoding: "utf8" })
  .split("\n")
  .filter(Boolean);

const hits = [];

for (const file of files) {
  let text;
  try {
    text = readFileSync(`${root}${file}`, "utf8");
  } catch {
    continue;
  }
  text.split("\n").forEach((line, i) => {
    let rest = line;
    if (file.endsWith("CHANGELOG.md")) rest = rest.replace(new RegExp("github[.]com/" + names[1] + "-ai/agent-office", "g"), "");
    for (const ok of allowed) rest = rest.replace(ok, "");
    if (banned.test(rest)) hits.push(`${file}:${i + 1}: ${line.trim()}`);
    banned.lastIndex = 0;
  });
}

if (hits.length > 0) {
  console.error(`name check failed, ${hits.length} line(s):\n${hits.join("\n")}`);
  process.exit(1);
}
console.log(`name check passed (${files.length} files)`);

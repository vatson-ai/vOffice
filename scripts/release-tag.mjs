// Release tag: after CI published a version to npm, tag it and write the
// GitHub release from the changelogs. Run by a maintainer on their own
// machine (GitHub Actions never writes to this repository).
//
//   pnpm release:tag --dry-run   print the notes, change nothing
//   pnpm release:tag             tag v<version> and every package, push the
//                                tags, create the GitHub release
//
// Needs a clean main that matches origin, every package of the version on
// npm, and the gh CLI signed in.

import { execFileSync } from "node:child_process";
import { readdirSync, readFileSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";

const root = fileURLToPath(new URL("..", import.meta.url));
const dry = process.argv.includes("--dry-run");
const run = (cmd, args, opts = {}) => (execFileSync(cmd, args, { cwd: root, encoding: "utf8", ...opts }) ?? "").trim();

const packages = readdirSync(join(root, "packages"), { withFileTypes: true })
  .filter((d) => d.isDirectory())
  .map((d) => {
    const dir = join(root, "packages", d.name);
    const pkg = JSON.parse(readFileSync(join(dir, "package.json"), "utf8"));
    return { dir, name: pkg.name, version: pkg.version, private: pkg.private };
  })
  .filter((p) => !p.private);

const versions = new Set(packages.map((p) => p.version));
if (versions.size !== 1) throw new Error(`packages do not share one version: ${[...versions].join(", ")}`);
const [version] = versions;
const tag = `v${version}`;

/** The changelog section of `version`, without dependency-only lines. */
function section(dir) {
  let text;
  try {
    text = readFileSync(join(dir, "CHANGELOG.md"), "utf8");
  } catch {
    return "";
  }
  const start = text.indexOf(`\n## ${version}\n`);
  if (start < 0) return "";
  const rest = text.slice(start + `\n## ${version}\n`.length);
  const end = rest.search(/\n## \d/);
  return (end < 0 ? rest : rest.slice(0, end))
    .split("\n")
    .filter((line) => !/^\s*- (Updated dependencies|@[\w-]+\/[\w-]+@)/.test(line) && !/^### /.test(line))
    .join("\n")
    .trim();
}

// The same change is often listed under several packages: keep its first entry.
const seen = new Set();
const parts = [];
for (const p of packages) {
  const entries = section(p.dir)
    .split(/\n(?=- )/)
    .map((e) => e.trim())
    .filter((e) => e.startsWith("- "))
    .map((e) => e.replace(/^- [0-9a-f]{7}: /, "- "))
    .filter((e) => !seen.has(e) && seen.add(e));
  if (entries.length > 0) parts.push(`### ${p.name}\n\n${entries.join("\n")}`);
}
const notes = `All ten packages are at ${version}. Install: \`npm i @vatsonai/ai-sdk-office\` or \`npx @vatsonai/office-mcp\`.\n\n${parts.join("\n\n")}\n`;

if (dry) {
  console.log(`${tag}\n\n${notes}`);
  process.exit(0);
}

if (run("git", ["status", "--porcelain"])) throw new Error("the working tree is not clean");
run("git", ["fetch", "-q", "origin", "main"]);
if (run("git", ["rev-parse", "HEAD"]) !== run("git", ["rev-parse", "origin/main"])) throw new Error("HEAD is not origin/main");
for (const p of packages) {
  const published = run("npm", ["view", `${p.name}@${version}`, "version"], { stdio: ["ignore", "pipe", "ignore"] });
  if (published !== version) throw new Error(`${p.name}@${version} is not on npm yet`);
}

run("git", ["tag", "-a", tag, "-m", tag]);
run("pnpm", ["changeset", "tag"], { stdio: "inherit" });
run("git", ["push", "origin", "--tags"], { stdio: "inherit" });
const file = join(tmpdir(), `release-${version}.md`);
writeFileSync(file, notes);
run("gh", ["release", "create", tag, "--title", tag, "--notes-file", file, "--verify-tag"], { stdio: "inherit" });
console.log(`released ${tag}`);

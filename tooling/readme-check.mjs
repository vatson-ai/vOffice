// README check: every code block in README.md that follows a
// `<!-- snippet: <path> -->` line must equal that file, so the snippets the
// README shows are the ones `pnpm --filter office-readme-examples typecheck`
// compiles. Usage: node tooling/readme-check.mjs

import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";

const root = fileURLToPath(new URL("..", import.meta.url));
const readme = readFileSync(`${root}README.md`, "utf8");
const SNIPPET = /<!-- snippet: ([^\s]+) -->\s*\n```\w*\n([\s\S]*?)```/g;

const problems = [];
let count = 0;
for (const [, path, body] of readme.matchAll(SNIPPET)) {
  count++;
  let file;
  try {
    file = readFileSync(`${root}${path}`, "utf8");
  } catch {
    problems.push(`${path}: file not found`);
    continue;
  }
  if (file.trim() !== body.trim()) problems.push(`${path}: README block differs from the file`);
}
if (count === 0) problems.push("no <!-- snippet: ... --> blocks found in README.md");

if (problems.length > 0) {
  console.error(`readme check failed:\n${problems.join("\n")}`);
  process.exit(1);
}
console.log(`readme check passed (${count} snippets)`);

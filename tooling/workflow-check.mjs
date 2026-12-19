// Workflow check: GitHub Actions never writes to this repository. No workflow
// may ask for write access to contents or pull requests, push with git, open
// pull requests through the changesets action, or keep the checkout token in
// the git config. Publishing to npm (id-token) and Pages deploys are allowed.
// Every action is pinned to a full commit SHA, so a moved tag cannot change
// what runs.
// Usage: node tooling/workflow-check.mjs

import { readdirSync, readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";

const dir = fileURLToPath(new URL("../.github/workflows/", import.meta.url));

const rules = [
  [/^\s*contents:\s*write\b/m, "asks for contents: write"],
  [/^\s*pull-requests:\s*write\b/m, "asks for pull-requests: write"],
  [/^\s*permissions:\s*write-all\b/m, "asks for write-all"],
  [/\bgit\s+push\b/, "runs git push"],
  [/uses:\s*changesets\/action@/, "uses changesets/action (it pushes and opens pull requests)"],
];

const problems = [];
for (const file of readdirSync(dir).filter((f) => /\.ya?ml$/.test(f))) {
  // Comments may explain what a maintainer runs by hand; only YAML is checked.
  const text = readFileSync(dir + file, "utf8").replace(/^\s*#.*$/gm, "");
  if (!/^permissions:/m.test(text)) problems.push(`${file}: no top-level permissions block (the default token may write)`);
  for (const [re, why] of rules) if (re.test(text)) problems.push(`${file}: ${why}`);
  const lines = text.split("\n");
  // Every action is pinned to a commit SHA (local actions and docker images aside).
  lines.forEach((line, i) => {
    const m = /^\s*(?:-\s*)?uses:\s*["']?([^\s"'#]+)/.exec(line);
    if (!m || m[1].startsWith("./") || m[1].startsWith("docker://")) return;
    if (!/@[0-9a-f]{40}$/.test(m[1])) problems.push(`${file}:${i + 1}: ${m[1]} is not pinned to a commit SHA`);
  });
  // Every checkout drops its token so no later step can push with it.
  lines.forEach((line, i) => {
    if (!/uses:\s*actions\/checkout@/.test(line)) return;
    const indent = line.indexOf("uses:");
    const block = [];
    // The step ends at the next step ("- ") or at a line indented less than "uses:".
    for (let j = i + 1; j < lines.length; j++) {
      const l = lines[j];
      if (l.trim() === "") continue;
      if (/^\s*-\s/.test(l) || l.search(/\S/) < indent) break;
      block.push(l);
    }
    if (!block.some((l) => /persist-credentials:\s*false/.test(l))) {
      problems.push(`${file}:${i + 1}: actions/checkout without persist-credentials: false`);
    }
  });
}

if (problems.length) {
  console.error(`Workflow check failed (GitHub Actions must not write to the repository; every action is pinned to a commit SHA):\n${problems.join("\n")}`);
  process.exit(1);
}
console.log("workflow check passed: no workflow can push or open pull requests, every action is pinned to a commit SHA");

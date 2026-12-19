// Workflow check: GitHub Actions never writes to a branch of this repository.
// No workflow may ask for write access to contents or pull requests, push with
// git, open pull requests through the changesets action, or keep the checkout
// token in the git config. Pages deploys are allowed.
// release.yml is the one exception: it pushes a release tag and writes the
// GitHub release. There, a job with write access runs no package code, and the
// only push is one tag.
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

/** The rules of release.yml, job by job. */
function releaseProblems(text) {
  const found = [];
  const [head, body] = text.split(/^jobs:\s*$/m);
  if (!/^permissions:\n {2}contents: read\n(?! )/m.test(head)) found.push("the workflow default must be contents: read only");
  for (const [re, why] of rules.slice(1)) if (!/git/.test(why) && re.test(text)) found.push(why);
  for (const job of body.split(/^(?= {2}[a-z-]+:\s*$)/m).filter((j) => /^ {2}[a-z-]+:/.test(j))) {
    const name = job.trim().split(":")[0];
    const writes = /^\s+[a-z-]+:\s*write\b/m.test(job);
    if (writes && /\b(pnpm|npx|yarn|corepack|node)\s|npm (ci|install|i|run|exec)\b(?! -g npm@\d)/.test(job.replace(/node-version/g, ""))) found.push(`job ${name} has write access and runs package code`);
    for (const line of job.split("\n").filter((l) => /\bgit\s+push\b/.test(l))) if (!/"refs\/tags\/\$TAG"\s*$/.test(line)) found.push(`job ${name} pushes something other than the release tag`);
  }
  return found;
}

const problems = [];
for (const file of readdirSync(dir).filter((f) => /\.ya?ml$/.test(f))) {
  // Comments may explain what a maintainer runs by hand; only YAML is checked.
  const text = readFileSync(dir + file, "utf8").replace(/^\s*#.*$/gm, "");
  if (!/^permissions:/m.test(text)) problems.push(`${file}: no top-level permissions block (the default token may write)`);
  if (file === "release.yml") problems.push(...releaseProblems(text).map((p) => `${file}: ${p}`));
  else for (const [re, why] of rules) if (re.test(text)) problems.push(`${file}: ${why}`);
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
  console.error(`Workflow check failed (GitHub Actions must not write to a branch; every action is pinned to a commit SHA):\n${problems.join("\n")}`);
  process.exit(1);
}
console.log("workflow check passed: no workflow can write to a branch or open pull requests, every action is pinned to a commit SHA");

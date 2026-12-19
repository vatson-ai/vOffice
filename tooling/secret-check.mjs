// Secret check: fails when a tracked file holds a key-shaped value or when an
// env file is tracked. Env vars and secrets never go into git.
// Usage: node tooling/secret-check.mjs            tracked and unignored files
//        node tooling/secret-check.mjs --history  every added line in `git log -p --all`
// The patterns are built from parts so this file does not match itself.

import { execFileSync } from "node:child_process";
import { readFileSync } from "node:fs";
import { basename } from "node:path";
import { fileURLToPath } from "node:url";

const root = fileURLToPath(new URL("..", import.meta.url));
const dash5 = "-".repeat(5);
const words = ["KEY", "TOKEN", "SECRET"];

const patterns = [
  { name: "provider key (sk-)", re: new RegExp("\\bs" + "k-[A-Za-z0-9_-]{20,}") },
  { name: "gateway key (vck_)", re: new RegExp("\\bv" + "ck_[A-Za-z0-9]{20,}") },
  { name: "private key block", re: new RegExp(dash5 + "BEGIN [A-Z ]+" + dash5) },
  {
    name: "named API key with a value",
    re: new RegExp("\\b(AI_GATEWAY_API_" + "KEY|OPENAI_API_" + "KEY|ANTHROPIC_API_" + "KEY)\\s*[=:]\\s*[\"']?[^\\s\"'$`{}<>]{8,}"),
  },
  {
    name: "32+ char value after KEY=/TOKEN=/SECRET=",
    re: new RegExp("\\b[A-Za-z0-9_]*(" + words.join("|") + ")\\s*[=:]\\s*[\"']?[A-Za-z0-9+/_=-]{32,}", "i"),
  },
];

/** `.env`, `.env.local`, `prod.env` and the like; `.env.example` is allowed. */
function isEnvFile(path) {
  const name = basename(path);
  if (name === ".env.example") return false;
  return name === ".env" || name.startsWith(".env.") || name.endsWith(".env");
}

function scanLine(line) {
  return patterns.filter((p) => p.re.test(line)).map((p) => p.name);
}

const git = (args) => execFileSync("git", args, { cwd: root, encoding: "utf8", maxBuffer: 512 * 1024 * 1024 });
const hits = [];

if (process.argv.includes("--history")) {
  let commit = "";
  let file = "";
  for (const line of git(["log", "-p", "--all", "--no-color", "--format=commit %H"]).split("\n")) {
    if (line.startsWith("commit ")) commit = line.slice(7, 17);
    else if (line.startsWith("+++ b/")) {
      file = line.slice(6);
      if (isEnvFile(file)) hits.push(`${commit} ${file}: env file committed`);
    } else if (line.startsWith("+") && !line.startsWith("+++")) {
      for (const name of scanLine(line)) hits.push(`${commit} ${file}: ${name}`);
    }
  }
} else {
  const files = git(["ls-files", "--cached", "--others", "--exclude-standard"]).split("\n").filter(Boolean);
  for (const file of files) {
    if (isEnvFile(file)) hits.push(`${file}: env file tracked`);
    let text;
    try {
      text = readFileSync(`${root}${file}`, "utf8");
    } catch {
      continue;
    }
    text.split("\n").forEach((line, i) => {
      for (const name of scanLine(line)) hits.push(`${file}:${i + 1}: ${name}`);
    });
  }
}

// Report locations and pattern names only, never the matched value.
if (hits.length > 0) {
  console.error(`secret check failed, ${hits.length} hit(s):\n${hits.join("\n")}`);
  process.exit(1);
}
console.log(`secret check passed${process.argv.includes("--history") ? " (full history)" : ""}`);

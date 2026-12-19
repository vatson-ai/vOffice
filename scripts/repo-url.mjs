// The one place that names the public repository. Every package.json
// (repository, homepage, bugs), README link, SECURITY.md, the issue template,
// the registry and docs/repo-settings.md use it. To move the repository,
// change REPO_URL and run `pnpm repo:set`; `pnpm repo:check` fails when a
// tracked file names any other GitHub repository of this project.
// Usage: node scripts/repo-url.mjs [--write]

import { execFileSync } from "node:child_process";
import { readFileSync, writeFileSync } from "node:fs";
import { fileURLToPath } from "node:url";

export const REPO_URL = "https://github.com/vatson-ai/vOffice";

/** `owner/name` of the repository. */
export const REPO_SLUG = REPO_URL.replace("https://github.com/", "");

/** Earlier and later slugs of this project, owner/name, swept to REPO_URL (built from parts so the name check does not match them). */
const OWNER = ["clau" + "sis-ai", "vat" + "sonai", "vat" + "son-ai"];
const SLUGS = new RegExp(`github\\.com/((?:${OWNER[0]}|${OWNER[1]}|${OWNER[2]})/agent-office|${OWNER[0]}/(?:eve|${"vat" + "son"})-office)(?=[/#.")\\s\`',;:\\]]|$)`, "g");

const root = fileURLToPath(new URL("..", import.meta.url));

function main() {
  const write = process.argv.includes("--write");
  const files = execFileSync("git", ["ls-files"], { cwd: root, encoding: "utf8" })
    .split("\n")
    .filter((f) => f && /\.(json|mdx?|ya?ml|mjs|ts|tsx)$/.test(f) && f !== "scripts/repo-url.mjs" && !f.endsWith("CHANGELOG.md") && f !== "pnpm-lock.yaml");
  const stale = [];
  for (const file of files) {
    const text = readFileSync(`${root}${file}`, "utf8");
    const next = text.replace(SLUGS, (m, slug) => (slug === REPO_SLUG ? m : `github.com/${REPO_SLUG}`));
    if (next === text) continue;
    if (write) writeFileSync(`${root}${file}`, next);
    else stale.push(file);
  }
  if (write) {
    console.log(`repository URLs set to ${REPO_URL}`);
  } else if (stale.length) {
    console.error(`These files name another repository than ${REPO_URL} (run pnpm repo:set):\n${stale.join("\n")}`);
    process.exit(1);
  } else {
    console.log(`repository URLs ok: ${REPO_URL}`);
  }
}

if (process.argv[1] && fileURLToPath(import.meta.url) === process.argv[1]) main();

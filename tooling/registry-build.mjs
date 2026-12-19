// Builds the static eve registry from registry/registry.json: a catalog at
// <out>/r/registry.json (for `eve registry list` and `eve registry search`) and
// one document per item at <out>/r/<name>.json (for `eve registry view` and
// `eve add`). The output is shadcn registry JSON, laid out like the output of
// `shadcn build`: the catalog lists the items without file contents, each item
// document carries its files with `content` inlined.
//
// It also checks the source: each item is a `registry:item` with explicit
// `registry:file` targets under `agent/`, every dependency is one of our
// published packages, and the office mount example equals the fixture agent's
// mount file (which CI builds and type-checks), so the registry never ships a
// mount that does not compile.
//
// Usage: node tooling/registry-build.mjs [--out public] [--check]
//   --check     validate only, write nothing.
//   --no-index  do not write <out>/index.html.

import { mkdirSync, readFileSync, readdirSync, writeFileSync } from "node:fs";
import { dirname, join, relative, resolve } from "node:path";
import { fileURLToPath } from "node:url";

const root = fileURLToPath(new URL("..", import.meta.url));
const args = process.argv.slice(2);
const checkOnly = args.includes("--check");
const outIndex = args.indexOf("--out");
const out = resolve(root, outIndex >= 0 ? args[outIndex + 1] : "public");

const sourceDir = join(root, "registry");
const registry = JSON.parse(readFileSync(join(sourceDir, "registry.json"), "utf8"));

const published = new Set(
  readdirSync(join(root, "packages")).map((dir) => {
    const pkg = JSON.parse(readFileSync(join(root, "packages", dir, "package.json"), "utf8"));
    return pkg.name;
  }),
);

const problems = [];
const items = [];

for (const item of registry.items ?? []) {
  const where = `item "${item.name}"`;
  if (!/^[a-z0-9][a-z0-9-]*$/.test(item.name ?? "")) problems.push(`${where}: name must be lower-case kebab`);
  if (item.type !== "registry:item") problems.push(`${where}: type must be "registry:item"`);
  for (const field of ["title", "description"]) {
    if (typeof item[field] !== "string" || item[field].length === 0) problems.push(`${where}: missing ${field}`);
  }
  for (const dep of item.dependencies ?? []) {
    const name = dep.replace(/(?<=.)@[^@/]+$/, "");
    if (!published.has(name)) problems.push(`${where}: dependency ${dep} is not a package of this repo`);
  }
  if (!Array.isArray(item.files) || item.files.length === 0) problems.push(`${where}: no files`);

  const files = [];
  for (const file of item.files ?? []) {
    if (file.type !== "registry:file") problems.push(`${where}: ${file.path} must be type "registry:file"`);
    if (typeof file.target !== "string" || !file.target.startsWith("agent/") || file.target.includes("..")) {
      problems.push(`${where}: ${file.path} needs a target under agent/`);
    }
    let content;
    try {
      content = readFileSync(join(sourceDir, file.path), "utf8");
    } catch {
      problems.push(`${where}: ${file.path} not found under registry/`);
      continue;
    }
    files.push({ path: file.path, content, type: file.type, target: file.target });
  }
  items.push({ ...item, files });
}

// The office mount example must be the one CI compiles in the fixture agent.
const fixtureMount = readFileSync(join(root, "examples/fixture-agent/agent/extensions/office.ts"), "utf8");
const office = items.find((item) => item.name === "office");
if (!office) problems.push('no "office" item');
else if (office.files[0]?.content.trim() !== fixtureMount.trim()) {
  problems.push("registry/extensions/office.ts differs from examples/fixture-agent/agent/extensions/office.ts");
}

if (problems.length > 0) {
  console.error(`registry build failed:\n${problems.join("\n")}`);
  process.exit(1);
}

if (checkOnly) {
  console.log(`registry check ok: ${items.length} item(s)`);
  process.exit(0);
}

const rDir = join(out, "r");
mkdirSync(rDir, { recursive: true });

const catalog = {
  $schema: registry.$schema,
  name: registry.name,
  homepage: registry.homepage,
  items: registry.items ?? [],
};
const written = [];
const write = (name, value) => {
  const path = join(rDir, name);
  mkdirSync(dirname(path), { recursive: true });
  writeFileSync(path, `${JSON.stringify(value, null, 2)}\n`);
  written.push(relative(root, path));
};

write("registry.json", catalog);
for (const item of items) {
  write(`${item.name}.json`, { $schema: "https://ui.shadcn.com/schema/registry-item.json", ...item });
}
// A static host serves index.html for the directory; a plain pointer helps a
// person who opens the bare URL. --no-index skips it, for a host with its own
// home page (the docs site).
if (!args.includes("--no-index")) {
writeFileSync(
  join(out, "index.html"),
  `<!doctype html><meta charset="utf-8"><title>Vatson Office registry</title>\n` +
    `<p>eve registry for Vatson Office. Catalog: <a href="r/registry.json">r/registry.json</a>. ` +
    `Source: <a href="${registry.homepage}">${registry.homepage}</a>.</p>\n`,
);
written.push(relative(root, join(out, "index.html")));
}
console.log(`registry built:\n${written.join("\n")}`);

// Pure parts and git helpers of the automatic release (docs/releasing.md).

import { execFileSync } from "node:child_process";

const LEVELS = ["patch", "minor", "major"];

export function parseVersion(text) {
  const m = /^v?(\d+)\.(\d+)\.(\d+)$/.exec(text);
  return m ? m.slice(1).map(Number) : null;
}

export function compareVersions(a, b) {
  const [x, y] = [parseVersion(a), parseVersion(b)];
  for (let i = 0; i < 3; i++) if (x[i] !== y[i]) return x[i] - y[i];
  return 0;
}

export function newestTag(tags) {
  return tags.filter((t) => t.startsWith("v") && parseVersion(t)).sort(compareVersions).at(-1);
}

/** "patch", "minor" or "major": the step from one version to a later one. */
export function bumpBetween(from, to) {
  if (compareVersions(to, from) <= 0) throw new Error(`${to} is not later than ${from}`);
  const [a, b] = [parseVersion(from), parseVersion(to)];
  return a[0] !== b[0] ? "major" : a[1] !== b[1] ? "minor" : "patch";
}

export const isAllowed = (bump, highest) => LEVELS.indexOf(bump) <= LEVELS.indexOf(highest);

/** The packages a changeset names. An empty changeset names none: it records that no release is needed. */
export function changesetPackages(text) {
  const front = /^---\r?\n([\s\S]*?)\r?\n?---/.exec(text)?.[1] ?? "";
  return [...front.matchAll(/^\s*["']?([^"'\s:]+)["']?\s*:\s*(patch|minor|major)\s*$/gm)].map((m) => m[1]);
}

/** The versions in the default catalog of pnpm-workspace.yaml. */
export function parseCatalog(yaml) {
  const block = /^catalog:\n((?:[ \t]+.*\n?|#.*\n?|\n)*)/m.exec(yaml)?.[1] ?? "";
  return Object.fromEntries([...block.matchAll(/^\s+["']?([^"'\s:]+)["']?:\s*["']?([^"'\n#]+?)["']?\s*$/gm)].map((m) => [m[1], m[2]]));
}

// office-compile carries these two inside its own code, so their updates reach users too.
const BUNDLED = { "@vatsonai/office-compile": ["pptxgenjs", "image-size"] };

/** What a user of the package installs or runs: its dependencies and peers, with catalog versions filled in. */
export function shippedDependencies(pkg, catalog) {
  const bundled = Object.fromEntries((BUNDLED[pkg.name] ?? []).map((n) => [n, pkg.devDependencies?.[n]]).filter(([, v]) => v));
  const all = { ...pkg.dependencies, ...pkg.peerDependencies, ...bundled };
  return Object.fromEntries(
    Object.entries(all)
      .filter(([, v]) => !v.startsWith("workspace:"))
      .map(([n, v]) => [n, v === "catalog:" ? catalog[n] : v]),
  );
}

export function dependencyChanges(before, after) {
  const names = [...new Set([...Object.keys(before), ...Object.keys(after)])].sort();
  return names.filter((n) => before[n] !== after[n]).map((n) => ({ name: n, from: before[n], to: after[n] }));
}

export function dependencyNote(changes) {
  const say = ({ name, from, to }) => (!from ? `add \`${name}\` ${to}` : !to ? `remove \`${name}\`` : `\`${name}\` ${from} to ${to}`);
  return `Dependency updates: ${changes.map(say).join(", ")}.`;
}

/** The entries of one version in a changelog, without dependency-only lines. */
export function changelogEntries(text, version) {
  const start = text.indexOf(`\n## ${version}\n`);
  if (start < 0) return [];
  const rest = text.slice(start + `\n## ${version}\n`.length);
  const end = rest.search(/\n## \d/);
  return (end < 0 ? rest : rest.slice(0, end))
    .split("\n")
    .filter((line) => !/^\s*- (Updated dependencies|@[\w-]+\/[\w-]+@)/.test(line) && !/^### /.test(line))
    .join("\n")
    .split(/\n(?=- )/)
    .map((e) => e.trim())
    .filter((e) => e.startsWith("- "))
    .map((e) => e.replace(/^- [0-9a-f]{7,}: /, "- "));
}

/** The release notes: every change once, under the first package that lists it. */
export function releaseNotes(version, packages) {
  const seen = new Set();
  const parts = [];
  for (const { name, changelog } of packages) {
    const entries = changelogEntries(changelog, version).filter((e) => !seen.has(e) && seen.add(e));
    if (entries.length > 0) parts.push(`### ${name}\n\n${entries.join("\n")}`);
  }
  return `All ten packages are at ${version}. Install: \`npm i @vatsonai/ai-sdk-office\` or \`npx @vatsonai/office-mcp\`.\n\n${parts.join("\n\n")}\n`;
}

/** Packages in an order where each one comes after the packages it depends on. */
export function publishOrder(packages) {
  const byName = new Map(packages.map((p) => [p.name, p]));
  const done = new Set();
  const order = [];
  const visit = (p, path) => {
    if (done.has(p.name)) return;
    if (path.includes(p.name)) throw new Error(`dependency cycle: ${[...path, p.name].join(" > ")}`);
    for (const dep of Object.keys(p.dependencies ?? {})) if (byName.has(dep)) visit(byName.get(dep), [...path, p.name]);
    done.add(p.name);
    order.push(p);
  };
  for (const p of [...packages].sort((a, b) => (a.name < b.name ? -1 : 1))) visit(p, []);
  return order;
}

export const gitIn = (cwd) => {
  const git = (...args) => execFileSync("git", args, { cwd, encoding: "utf8", stdio: ["ignore", "pipe", "pipe"] }).trim();
  git.ok = (...args) => {
    try {
      git(...args);
      return true;
    } catch {
      return false;
    }
  };
  return git;
};

/**
 * The newest release and the commit on this branch that it was made from. An
 * automatic release commit sits beside main, so the base is its parent. A
 * release made by hand is on main, so the base is the tagged commit.
 */
export function lastRelease(git) {
  const tag = newestTag(git("tag", "--list", "v*").split("\n"));
  if (!tag) throw new Error("no release tag found; fetch the tags first");
  const commit = git("rev-parse", `${tag}^{commit}`);
  if (git.ok("merge-base", "--is-ancestor", commit, "HEAD")) return { tag, base: commit };
  const parent = git("rev-parse", `${commit}^`);
  if (git.ok("merge-base", "--is-ancestor", parent, "HEAD")) return { tag, base: parent };
  throw new Error(`${tag} was not made from this branch`);
}

const changesetFiles = (git, ref) =>
  git("ls-tree", "--name-only", ref, ".changeset/")
    .split("\n")
    .filter((f) => f.endsWith(".md") && !f.endsWith("/README.md"));

/** Changesets at HEAD, split into the ones a release already used and the new ones. */
export function splitChangesets(git, base) {
  const used = new Set(changesetFiles(git, base));
  const now = changesetFiles(git, "HEAD");
  return { released: now.filter((f) => used.has(f)), pending: now.filter((f) => !used.has(f)) };
}

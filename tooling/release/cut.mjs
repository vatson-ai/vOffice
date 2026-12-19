// Cuts a release beside the current commit of main. The branch never changes:
// the result is one commit on a detached HEAD with a tag on it.
//
//   node tooling/release/cut.mjs [--highest patch|minor|major]   make the next release
//   node tooling/release/cut.mjs --tag v0.3.3                    check out a release that exists, to publish it again
//   node tooling/release/cut.mjs --sync                          bring versions and changelogs of the last release
//                                                                to this branch, as plain file changes
//
// Prints key=value lines for $GITHUB_OUTPUT: skip, reason, tag, version.

import { execFileSync } from "node:child_process";
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { parseArgs } from "node:util";

import { bumpBetween, changesetPackages, compareVersions, dependencyChanges, dependencyNote, gitIn, isAllowed, lastRelease, parseCatalog, parseVersion, releaseNotes, shippedDependencies, splitChangesets } from "./lib.mjs";
import { readPackages, root, setVersion, sharedVersion } from "./workspace.mjs";

const { values } = parseArgs({ options: { highest: { type: "string", default: "patch" }, tag: { type: "string" }, sync: { type: "boolean" } } });
const git = gitIn(root);
const read = (path) => readFileSync(join(root, path), "utf8");

function finish(result) {
  for (const [key, value] of Object.entries(result)) console.log(`${key}=${value}`);
  process.exit(0);
}
const skip = (reason) => {
  console.error(`no release: ${reason}`);
  finish({ skip: true, reason });
};

/** Puts the versions and changelogs of the last release in the work tree and removes the changesets it used. */
function applyLastRelease(tag, released) {
  if (compareVersions(sharedVersion(), tag) < 0) {
    git("checkout", tag, "--", ...readPackages().map((p) => `${p.dir}/CHANGELOG.md`));
    setVersion(tag.slice(1));
  }
  for (const file of released) rmSync(join(root, file));
}

/** A changeset for dependency updates that reach users and that no pending changeset covers. */
function coverDependencies(base, pending) {
  const covered = new Set(pending.flatMap((f) => changesetPackages(read(f))));
  const [before, after] = [parseCatalog(git("show", `${base}:pnpm-workspace.yaml`)), parseCatalog(read("pnpm-workspace.yaml"))];
  for (const pkg of readPackages()) {
    if (covered.has(pkg.name) || !git.ok("cat-file", "-e", `${base}:${pkg.dir}/package.json`)) continue;
    const old = JSON.parse(git("show", `${base}:${pkg.dir}/package.json`));
    const changes = dependencyChanges(shippedDependencies(old, before), shippedDependencies(pkg, after));
    if (changes.length === 0) continue;
    const file = `.changeset/dependencies-${pkg.dir.split("/")[1]}.md`;
    writeFileSync(join(root, file), `---\n"${pkg.name}": patch\n---\n\n${dependencyNote(changes)}\n`);
    pending.push(file);
  }
}

if (git("status", "--porcelain")) throw new Error("the work tree is not clean");
if (!["patch", "minor", "major"].includes(values.highest)) throw new Error("--highest is patch, minor or major");

if (values.tag) {
  if (!/^v/.test(values.tag) || !parseVersion(values.tag)) throw new Error("--tag looks like v0.3.3");
  git("checkout", "--detach", `refs/tags/${values.tag}`);
  finish({ skip: false, tag: values.tag, version: values.tag.slice(1) });
}

const last = lastRelease(git);
const { released, pending } = splitChangesets(git, last.base);

if (values.sync) {
  applyLastRelease(last.tag, released);
  git("add", "-A");
  console.error(`files match ${last.tag} and are staged; commit them on a branch`);
  process.exit(0);
}

applyLastRelease(last.tag, released);
const from = sharedVersion();
coverDependencies(last.base, pending);
if (!pending.some((f) => changesetPackages(read(f)).length > 0)) skip(`nothing new for users since ${last.tag}`);

execFileSync("pnpm", ["exec", "changeset", "version"], { cwd: root, stdio: ["ignore", 2, 2] });
const version = sharedVersion();
const bump = bumpBetween(from, version);
if (!isAllowed(bump, values.highest)) skip(`${version} is a ${bump} release and needs a maintainer to start it`);

const tag = `v${version}`;
const notes = releaseNotes(version, readPackages().map((p) => ({ name: p.name, changelog: read(`${p.dir}/CHANGELOG.md`) })));
git("switch", "--detach");
git("add", "-A");
git("commit", "-q", "-m", `chore(release): ${tag}`);
git("tag", "-a", tag, "--cleanup=verbatim", "-m", notes);
console.error(`cut ${tag}`);
finish({ skip: false, tag, version });

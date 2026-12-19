import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { dirname, join } from "node:path";
import { test } from "node:test";

import { bumpBetween, changesetPackages, dependencyChanges, dependencyNote, gitIn, isAllowed, lastRelease, newestTag, parseCatalog, publishOrder, releaseNotes, shippedDependencies, splitChangesets } from "./lib.mjs";
import { readPackages } from "./workspace.mjs";

function repo() {
  const dir = mkdtempSync(join(tmpdir(), "release-test-"));
  const git = gitIn(dir);
  git("init", "-q", "-b", "main");
  git("config", "user.name", "Test");
  git("config", "user.email", "test@example.com");
  const commit = (files, message = "change") => {
    for (const [path, text] of Object.entries(files)) {
      mkdirSync(dirname(join(dir, path)), { recursive: true });
      if (text === null) rmSync(join(dir, path));
      else writeFileSync(join(dir, path), text);
    }
    git("add", "-A");
    git("commit", "-q", "-m", message);
    return git("rev-parse", "HEAD");
  };
  return { dir, git, commit };
}

test("newestTag compares numbers, not text, and ignores package tags", () => {
  assert.equal(newestTag(["v0.3.9", "v0.3.10", "@vatsonai/office-spec@0.9.0", "vnext", ""]), "v0.3.10");
});

test("bumps", () => {
  assert.equal(bumpBetween("0.3.2", "0.3.3"), "patch");
  assert.equal(bumpBetween("0.3.2", "0.4.0"), "minor");
  assert.equal(bumpBetween("0.3.2", "1.0.0"), "major");
  assert.throws(() => bumpBetween("0.3.2", "0.3.2"));
  assert.equal(isAllowed("patch", "patch"), true);
  assert.equal(isAllowed("minor", "patch"), false);
  assert.equal(isAllowed("minor", "major"), true);
});

test("changesetPackages reads the front matter only, and an empty changeset names nothing", () => {
  assert.deepEqual(changesetPackages('---\n"@vatsonai/office-spec": patch\n"@vatsonai/office-mcp": minor\n---\n\nfoo: patch\n'), ["@vatsonai/office-spec", "@vatsonai/office-mcp"]);
  assert.deepEqual(changesetPackages("---\n---\n"), []);
});

test("a release on main: the base is the tagged commit", () => {
  const { git, commit } = repo();
  const released = commit({ ".changeset/README.md": "x", a: "1" });
  git("tag", "v0.3.2");
  commit({ ".changeset/one.md": "x" });
  assert.deepEqual(lastRelease(git), { tag: "v0.3.2", base: released });
  assert.deepEqual(splitChangesets(git, released), { released: [], pending: [".changeset/one.md"] });
});

test("a release beside main: used changesets stay on main and are not released twice", () => {
  const { git, commit } = repo();
  commit({ a: "1" });
  git("tag", "v0.3.2");
  const from = commit({ ".changeset/one.md": "x" });
  git("switch", "-q", "--detach");
  commit({ ".changeset/one.md": null, version: "0.3.3" }, "chore(release): v0.3.3");
  git("tag", "v0.3.3");
  git("switch", "-q", "main");
  commit({ ".changeset/two.md": "x" });
  const last = lastRelease(git);
  assert.deepEqual(last, { tag: "v0.3.3", base: from });
  assert.deepEqual(splitChangesets(git, last.base), { released: [".changeset/one.md"], pending: [".changeset/two.md"] });
});

test("a tag from another line of history stops the release", () => {
  const { git, commit } = repo();
  commit({ a: "1" });
  git("switch", "-q", "--orphan", "other");
  commit({ b: "1" });
  commit({ b: "2" });
  git("tag", "v9.0.0");
  git("switch", "-q", "main");
  assert.throws(() => lastRelease(git), /not made from this branch/);
});

test("dependency updates: catalog versions count, workspace and dev dependencies do not", () => {
  const before = parseCatalog('packages:\n  - "x"\n\ncatalog:\n  "jszip": "^3.10.1"\n  zod: ^4.0.0\n\nonlyBuiltDependencies:\n  - esbuild\n');
  assert.deepEqual(before, { jszip: "^3.10.1", zod: "^4.0.0" });
  const pkg = { name: "@vatsonai/office-compile", dependencies: { jszip: "catalog:", "@vatsonai/office-spec": "workspace:^" }, devDependencies: { vitest: "^5", "image-size": "^2.0.0" } };
  const old = shippedDependencies(pkg, before);
  assert.deepEqual(old, { jszip: "^3.10.1", "image-size": "^2.0.0" });
  const changes = dependencyChanges(old, shippedDependencies({ ...pkg, devDependencies: { vitest: "^6", "image-size": "^2.0.0" } }, { jszip: "^3.10.2" }));
  assert.equal(dependencyNote(changes), "Dependency updates: `jszip` ^3.10.1 to ^3.10.2.");
});

test("notes list a shared change once and skip dependency lines", () => {
  const log = "# x\n\n## 0.3.3\n\n### Patch Changes\n\n- abc1234: Fix tables.\n\n  More.\n- Updated dependencies [abc1234]\n  - @vatsonai/office-spec@0.3.3\n\n## 0.3.2\n\n- Old.\n";
  const notes = releaseNotes("0.3.3", [{ name: "a", changelog: log }, { name: "b", changelog: log }]);
  assert.match(notes, /### a\n\n- Fix tables\.\n\n {2}More\./);
  assert.doesNotMatch(notes, /### b|Old|Updated dependencies/);
});

test("every package is published after the packages it needs", () => {
  const order = publishOrder(readPackages()).map((p) => p.name);
  assert.equal(order.length, 10);
  for (const p of readPackages()) for (const dep of Object.keys(p.dependencies ?? {})) if (order.includes(dep)) assert.ok(order.indexOf(dep) < order.indexOf(p.name), `${dep} before ${p.name}`);
});

test("the workflow guard accepts the workflows", () => {
  execFileSync("node", [new URL("../workflow-check.mjs", import.meta.url).pathname], { stdio: "pipe" });
});

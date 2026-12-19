// Fails a pull request that changes what a package ships and brings no
// changeset. `pnpm changeset --empty` records that users will not notice it.
// Dependency updates need none: the release writes their changeset.
// Usage: node tooling/release/changeset-check.mjs <base commit>

import { gitIn } from "./lib.mjs";
import { root } from "./workspace.mjs";

const base = process.argv[2];
if (!base) throw new Error("usage: node tooling/release/changeset-check.mjs <base commit>");
const git = gitIn(root);
const changed = (...args) => git("diff", "--name-only", ...args, `${base}...HEAD`).split("\n").filter(Boolean);

const shipped = changed().filter((f) => /^packages\/[^/]+\/(src|extension)\//.test(f));
const added = changed("--diff-filter=A").filter((f) => /^\.changeset\/.+\.md$/.test(f));
if (shipped.length > 0 && added.length === 0) {
  console.error(`This pull request changes package code and has no changeset:\n${shipped.slice(0, 20).join("\n")}\n\nRun \`pnpm changeset\`. If a user cannot notice the change, run \`pnpm changeset --empty\`.`);
  process.exit(1);
}
console.log(shipped.length > 0 ? `changeset found: ${added.join(", ")}` : "no package code changed");

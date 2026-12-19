// Packs the ten packages for publishing: the tarballs, the order to publish
// them in, and the release notes.
// Usage (after a build): node tooling/release/pack.mjs <folder>

import { execFileSync } from "node:child_process";
import { mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { join, resolve } from "node:path";

import { publishOrder, releaseNotes } from "./lib.mjs";
import { readPackages, root, sharedVersion } from "./workspace.mjs";

if (!process.argv[2]) throw new Error("usage: node tooling/release/pack.mjs <folder>");
const out = resolve(process.argv[2]);
mkdirSync(out, { recursive: true });

const packages = readPackages();
const version = sharedVersion(packages);
const list = publishOrder(packages).map((p) => {
  execFileSync("pnpm", ["pack", "--pack-destination", out], { cwd: join(root, p.dir), stdio: ["ignore", "ignore", "inherit"] });
  return `${p.name} ${p.name.replace("@", "").replace("/", "-")}-${version}.tgz`;
});
writeFileSync(join(out, "order.txt"), list.join("\n") + "\n");
writeFileSync(join(out, "notes.md"), releaseNotes(version, packages.map((p) => ({ name: p.name, changelog: readFileSync(join(root, p.dir, "CHANGELOG.md"), "utf8") }))));
console.log(list.join("\n"));

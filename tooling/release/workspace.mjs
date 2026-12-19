// Reads and writes the published packages of this repository.

import { readdirSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { fileURLToPath } from "node:url";

export const root = fileURLToPath(new URL("../..", import.meta.url));

export function readPackages() {
  return readdirSync(join(root, "packages"), { withFileTypes: true })
    .filter((d) => d.isDirectory())
    .map((d) => ({ dir: `packages/${d.name}`, ...JSON.parse(readFileSync(join(root, "packages", d.name, "package.json"), "utf8")) }))
    .filter((p) => !p.private);
}

export function sharedVersion(packages = readPackages()) {
  const versions = new Set(packages.map((p) => p.version));
  if (versions.size !== 1) throw new Error(`packages do not share one version: ${[...versions].join(", ")}`);
  return [...versions][0];
}

export function setVersion(version) {
  for (const { dir } of readPackages()) {
    const path = join(root, dir, "package.json");
    const text = readFileSync(path, "utf8");
    writeFileSync(path, text.replace(/^( {2}"version": ")[^"]+(")/m, (_, a, b) => a + version + b));
  }
}

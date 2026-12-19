// A read-only npm registry for local end-to-end checks before the packages are
// on npm. It serves the tarballs in one directory (from `pnpm pack`) as
// packuments and tarball downloads, so `eve add` and `pnpm add` resolve
// `@vatsonai/*` exactly as they would from npmjs.org. Point only the scope at
// it in the test project's .npmrc:
//
//   @vatsonai:registry=http://127.0.0.1:4874/
//
// Usage: node tooling/local-npm.mjs <tarball dir> [port=4874]
// Never publish to it and never use it outside a scratch project.

import { createHash } from "node:crypto";
import { readFileSync, readdirSync } from "node:fs";
import { createServer } from "node:http";
import { join, resolve } from "node:path";
import { gunzipSync } from "node:zlib";

const dir = resolve(process.argv[2] ?? ".");
const port = Number(process.argv[3] ?? 4874);
const base = `http://127.0.0.1:${port}`;

/** package.json of a tarball: the first "package/package.json" tar entry. */
function manifest(tgz) {
  const tar = gunzipSync(tgz);
  for (let offset = 0; offset + 512 <= tar.length; ) {
    const name = tar.subarray(offset, offset + 100).toString("utf8").replace(/\0.*$/s, "");
    const size = Number.parseInt(tar.subarray(offset + 124, offset + 136).toString("utf8").trim() || "0", 8);
    if (name === "package/package.json") return JSON.parse(tar.subarray(offset + 512, offset + 512 + size).toString("utf8"));
    offset += 512 + Math.ceil(size / 512) * 512;
  }
  throw new Error("no package/package.json in tarball");
}

const packages = new Map();
const files = new Map();
for (const file of readdirSync(dir).filter((f) => f.endsWith(".tgz"))) {
  const tgz = readFileSync(join(dir, file));
  const pkg = manifest(tgz);
  files.set(file, tgz);
  const entry = packages.get(pkg.name) ?? { name: pkg.name, "dist-tags": {}, versions: {} };
  entry.versions[pkg.version] = {
    ...pkg,
    dist: {
      tarball: `${base}/-/${file}`,
      shasum: createHash("sha1").update(tgz).digest("hex"),
      integrity: `sha512-${createHash("sha512").update(tgz).digest("base64")}`,
    },
  };
  entry["dist-tags"].latest = pkg.version;
  packages.set(pkg.name, entry);
}

createServer((req, res) => {
  const path = decodeURIComponent((req.url ?? "/").split("?")[0]).replace(/^\//, "");
  const send = (status, body, type = "application/json") => {
    res.writeHead(status, { "content-type": type });
    res.end(body);
  };
  if (path.startsWith("-/")) {
    const tgz = files.get(path.slice(2));
    return tgz ? send(200, tgz, "application/octet-stream") : send(404, "{}");
  }
  const [name, tag] = path.startsWith("@") ? [path.split("/").slice(0, 2).join("/"), path.split("/")[2]] : path.split("/");
  const entry = packages.get(name);
  if (!entry) return send(404, JSON.stringify({ error: "not found" }));
  if (tag) {
    const version = entry["dist-tags"][tag] ?? tag;
    return entry.versions[version] ? send(200, JSON.stringify(entry.versions[version])) : send(404, "{}");
  }
  return send(200, JSON.stringify(entry));
}).listen(port, "127.0.0.1", () => {
  console.log(`local npm on ${base} serving ${[...packages.keys()].join(", ")}`);
});

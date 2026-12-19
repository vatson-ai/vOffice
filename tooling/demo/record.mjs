// Records the README demo: a fresh eve agent installs the extension through
// the registry, is asked for a workbook, and the file it made is rendered.
// Every command and every line of output in the GIF comes from a real run of
// this script; nothing is typed in by hand. The model is the fixture agent's
// scripted model (no provider, no key): it calls office__create_workbook with
// the example spec, then office__read_text on the file.
//
// Steps:
// 1. Pack the five packages (run `pnpm build` first) and build the registry.
// 2. Serve the registry (public/) and a local read-only npm for @vatsonai/*
//    (tooling/local-npm.mjs), unless --registry-url points at a live
//    registry and --public-npm says the packages are on npm.
// 3. `eve init` a scratch agent, `eve registry add`, `eve add @vatsonai/office`.
// 4. Swap in the scripted model, start `eve dev --no-ui`, send one message
//    over the HTTP API and print the tool calls from the session stream.
// 5. Render the .xlsx from the session sandbox with LibreOffice and Poppler.
// 6. frames.py draws the terminal frames and ffmpeg makes docs/assets/demo.gif.
//
// Needs: Node 24+, pnpm, LibreOffice (soffice), Poppler (pdftoppm), ffmpeg,
// python3 with Pillow. It checks for them first and stops with a list of what
// is missing; it installs nothing.
//
// Usage: pnpm build && node tooling/demo/record.mjs
//        [--registry-url https://office.vatson.ai/r/{name}.json] [--public-npm]
//        [--out docs/assets/demo.gif] [--keep]

import { execFileSync, spawn, spawnSync } from "node:child_process";
import { copyFileSync, existsSync, mkdirSync, mkdtempSync, readFileSync, readdirSync, rmSync, statSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";
import { fileURLToPath } from "node:url";

const root = fileURLToPath(new URL("../..", import.meta.url));
const args = process.argv.slice(2);
const flag = (name) => args.includes(name);
const option = (name, fallback) => (args.includes(name) ? args[args.indexOf(name) + 1] : fallback);

const out = resolve(root, option("--out", "docs/assets/demo.gif"));
const liveRegistry = option("--registry-url", null);
const publicNpm = flag("--public-npm");
const REGISTRY_PORT = 4873;
const NPM_PORT = 4874;
const DEV_PORT = 4880;
const eveBin = join(root, "examples/fixture-agent/node_modules/.bin/eve");

// --- 0. tools -------------------------------------------------------------
const missing = [];
const has = (cmd, versionArg = "--version") => spawnSync(cmd, [versionArg], { stdio: "ignore" }).status === 0;
if (!has("pnpm")) missing.push("pnpm");
if (!has("ffmpeg", "-version")) missing.push("ffmpeg (brew install ffmpeg)");
if (!has("soffice")) missing.push("LibreOffice soffice (brew install --cask libreoffice)");
if (!has("pdftoppm", "-v")) missing.push("Poppler pdftoppm (brew install poppler)");
if (spawnSync("python3", ["-c", "import PIL"], { stdio: "ignore" }).status !== 0) missing.push("python3 with Pillow (pip install pillow)");
if (!existsSync(eveBin)) missing.push("eve in examples/fixture-agent (pnpm install)");
if (!existsSync(join(root, "packages/eve-office/dist"))) missing.push("built packages (pnpm build)");
if (missing.length > 0) {
  console.error(`demo: missing tools, nothing recorded:\n- ${missing.join("\n- ")}`);
  process.exit(1);
}

const work = mkdtempSync(join(tmpdir(), "office-demo-"));
const tarballs = join(work, "tarballs");
mkdirSync(tarballs);
const children = [];
const cleanup = () => {
  for (const child of children) child.kill();
  if (!flag("--keep")) rmSync(work, { recursive: true, force: true });
};
process.on("exit", cleanup);
process.on("SIGINT", () => process.exit(130));

const log = (line) => console.log(`demo: ${line}`);

// --- 1. pack + registry ---------------------------------------------------
log("packing");
for (const pkg of ["office-spec", "office-compile", "office-render", "office-read", "eve-office"]) {
  execFileSync("pnpm", ["pack", "--pack-destination", tarballs], { cwd: join(root, "packages", pkg), stdio: "ignore" });
}
execFileSync("node", [join(root, "tooling/registry-build.mjs"), "--out", join(work, "public")], { stdio: "ignore" });

// --- 2. servers -----------------------------------------------------------
// Both servers run as child processes: the install steps below block this
// process, so a server in it could not answer.
if (!liveRegistry) {
  children.push(spawn("python3", ["-m", "http.server", String(REGISTRY_PORT), "--bind", "127.0.0.1", "--directory", join(work, "public")], { stdio: "ignore" }));
}
if (!publicNpm) {
  const npm = spawn("node", [join(root, "tooling/local-npm.mjs"), tarballs, String(NPM_PORT)], { stdio: "ignore" });
  children.push(npm);
}
await new Promise((done) => setTimeout(done, 1000));
const registryUrl = liveRegistry ?? `http://127.0.0.1:${REGISTRY_PORT}/r/{name}.json`;

// --- 3. scratch agent + install ------------------------------------------
const scenes = [];
const app = join(work, "my-agent");
const run = (cmd, cmdArgs, opts = {}) => {
  const result = spawnSync(cmd, cmdArgs, { cwd: app, encoding: "utf8", env: { ...process.env, NO_COLOR: "1", FORCE_COLOR: "0" }, ...opts });
  if (result.status !== 0) {
    console.error(result.stdout, result.stderr);
    throw new Error(`${cmd} ${cmdArgs.join(" ")} failed`);
  }
  return `${result.stdout}\n${result.stderr}`;
};
/** Lines worth showing: the CLI's own result lines, without spinners. */
const keep = (text, test) => text.split("\n").map((l) => l.trimEnd()).filter((l) => l && test(l));

log("eve init");
run(eveBin, ["init", app, "-n"], { cwd: work });
if (!publicNpm) writeFileSync(join(app, ".npmrc"), `@vatsonai:registry=http://127.0.0.1:${NPM_PORT}/\n`);
const workspace = join(app, "pnpm-workspace.yaml");
writeFileSync(workspace, readFileSync(workspace, "utf8").replace(/allowBuilds:\n/, 'allowBuilds:\n  "@ironcalc/nodejs": true\n'));

log("eve registry add / eve add");
const eve = "node_modules/.bin/eve";
const added = run(eve, ["registry", "add", `@vatsonai=${registryUrl}`]);
scenes.push({ cmd: `eve registry add @vatsonai=${registryUrl}`, out: keep(added, (l) => l.startsWith("Added")) });
const installed = run(eve, ["add", "@vatsonai/office", "--yes"]);
// stdout and stderr arrive separately; show the result lines, then the file list.
scenes.push({
  cmd: "eve add @vatsonai/office --yes",
  out: [...keep(installed, (l) => l.startsWith("✔")), ...keep(installed, (l) => l.trim().startsWith("- agent/"))],
});
scenes.push({ cmd: "cat agent/extensions/office.ts", out: readFileSync(join(app, "agent/extensions/office.ts"), "utf8").trimEnd().split("\n") });

// --- 4. one turn with the scripted model ---------------------------------
log("scripted turn");
run("pnpm", ["add", "@vatsonai/office-spec"]);
mkdirSync(join(app, "agent/lib"), { recursive: true });
copyFileSync(join(root, "examples/fixture-agent/agent/lib/script.ts"), join(app, "agent/lib/script.ts"));
writeFileSync(
  join(app, "agent/agent.ts"),
  `import { defineAgent } from "eve";\nimport { mockModel } from "eve/evals";\n\nimport { respond } from "./lib/script";\n\n` +
    `// Scripted model for the demo: no provider, no key.\n` +
    `export default defineAgent({ model: mockModel({ modelId: "office-script", provider: "fixtures", respond }) });\n`,
);

const dev = spawn(join(app, eve), ["dev", "--no-ui", "--port", String(DEV_PORT)], { cwd: app, stdio: ["ignore", "pipe", "pipe"] });
children.push(dev);
await new Promise((done, fail) => {
  const timer = setTimeout(() => fail(new Error("eve dev did not start in 120 s")), 120_000);
  dev.stdout.on("data", (chunk) => {
    if (String(chunk).includes("ready at")) {
      clearTimeout(timer);
      done();
    }
  });
});

const base = `http://127.0.0.1:${DEV_PORT}/eve/v1`;
const message = "fixture: workbook";
const session = await (await fetch(`${base}/session`, { method: "POST", headers: { "content-type": "application/json" }, body: JSON.stringify({ message }) })).json();
const stream = await fetch(`${base}/session/${session.sessionId}/stream`);
const reader = stream.body.getReader();
const transcript = [];
let buffer = "";
let sandboxPath = null;
const short = (value, max = 70) => (value.length > max ? `${value.slice(0, max - 3)}...` : value);
reading: for (;;) {
  const { value, done } = await reader.read();
  if (done) break;
  buffer += new TextDecoder().decode(value);
  let newline;
  while ((newline = buffer.indexOf("\n")) >= 0) {
    const line = buffer.slice(0, newline);
    buffer = buffer.slice(newline + 1);
    if (!line.trim()) continue;
    for (const fact of JSON.parse(line).facts ?? []) {
      const data = fact.data ?? {};
      if (fact.type === "call.requested") transcript.push(`  tool  ${data.capability?.name}`);
      if (fact.type === "call.settled") {
        const output = data.output ?? {};
        if (output.file) {
          sandboxPath = output.file.path;
          transcript.push(`        ${output.file.path} (${Math.round(output.file.size / 1024)} KB)`);
          transcript.push(`        ${short(output.summary ?? "", 96)}`);
        } else if (output.text) {
          for (const textLine of output.text.split("\n").slice(0, 4)) transcript.push(`        ${short(textLine, 72)}`);
        }
      }
      if (fact.type === "turn.settled") break reading;
    }
  }
}
reader.cancel().catch(() => {});
scenes.push({
  cmd: `curl -X POST localhost:${DEV_PORT}/eve/v1/session -H 'content-type: application/json' -d '{"message":"${message}"}'`,
  out: transcript,
  note: "eve dev is running; the model is scripted (no provider, no key)",
});

// --- 5. render the file ---------------------------------------------------
log("render");
if (!sandboxPath) throw new Error("the turn made no file");
const findFile = (dir, name) => {
  for (const entry of readdirSync(dir, { withFileTypes: true })) {
    const path = join(dir, entry.name);
    if (entry.isDirectory()) {
      const found = findFile(path, name);
      if (found) return found;
    } else if (path.endsWith(name)) return path;
  }
  return null;
};
const xlsx = findFile(join(app, ".eve/sandbox-cache"), sandboxPath);
if (!xlsx) throw new Error(`could not find ${sandboxPath} in the local sandbox cache`);
const { findOfficeTools, renderToPngs } = await import(join(root, "packages/office-render/dist/index.js"));
const { pages } = await renderToPngs(readFileSync(xlsx), "xlsx", { tools: findOfficeTools(), dpi: 110 });
const renders = pages.map((page, i) => {
  const png = join(work, `page-${i + 1}.png`);
  writeFileSync(png, page);
  return png;
});

// --- 6. frames + GIF ------------------------------------------------------
log("frames");
const scenesFile = join(work, "scenes.json");
writeFileSync(scenesFile, JSON.stringify({ scenes, renders, title: sandboxPath.split("/").pop() }));
const frames = join(work, "frames");
execFileSync("python3", [join(root, "tooling/demo/frames.py"), scenesFile, frames], { stdio: "inherit" });
mkdirSync(resolve(out, ".."), { recursive: true });
execFileSync(
  "ffmpeg",
  ["-y", "-loglevel", "error", "-f", "concat", "-safe", "0", "-i", join(frames, "list.txt"),
    "-vf", "split[a][b];[a]palettegen=max_colors=96[p];[b][p]paletteuse=dither=none", "-loop", "0", out],
  { stdio: "inherit" },
);
log(`wrote ${out} (${Math.round(statSync(out).size / 1024)} KB)`);

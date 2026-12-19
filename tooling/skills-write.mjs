// Writes the Office skills (skills/<name>/SKILL.md and references/) from the guide text and playbooks in
// @vatsonai/office-tools. Build that package first: pnpm skills:write does.
// The office-tools test "matches the files in skills/" fails when they are stale.

import { mkdirSync, rmSync, writeFileSync } from "node:fs";
import { dirname } from "node:path";
import { fileURLToPath } from "node:url";

import { officeSkills } from "../packages/office-tools/dist/index.js";

const root = fileURLToPath(new URL("..", import.meta.url));
for (const skill of officeSkills()) {
  const dir = `${root}skills/${skill.name}`;
  rmSync(`${dir}/references`, { recursive: true, force: true });
  mkdirSync(dir, { recursive: true });
  writeFileSync(`${dir}/SKILL.md`, skill.content);
  console.log(`skills/${skill.name}/SKILL.md`);
  for (const file of skill.files) {
    mkdirSync(dirname(`${dir}/${file.path}`), { recursive: true });
    writeFileSync(`${dir}/${file.path}`, file.content);
    console.log(`skills/${skill.name}/${file.path}`);
  }
}

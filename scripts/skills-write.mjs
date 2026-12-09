// Writes the Office skills (skills/<name>/SKILL.md) from the guide text in
// @vatsonai/office-tools. Build that package first: pnpm skills:write does.
// The office-tools test "matches the files in skills/" fails when they are stale.

import { mkdirSync, writeFileSync } from "node:fs";
import { fileURLToPath } from "node:url";

import { officeSkills } from "../packages/office-tools/dist/index.js";

const root = fileURLToPath(new URL("..", import.meta.url));
for (const skill of officeSkills()) {
  mkdirSync(`${root}skills/${skill.name}`, { recursive: true });
  writeFileSync(`${root}skills/${skill.name}/SKILL.md`, skill.content);
  console.log(`skills/${skill.name}/SKILL.md`);
}

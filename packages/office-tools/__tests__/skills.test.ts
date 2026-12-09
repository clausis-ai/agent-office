import { existsSync, readFileSync, readdirSync } from "node:fs";
import { describe, expect, it } from "vitest";

import { officePlaybooks } from "../src/playbooks";
import { officeSkills } from "../src/skills";

const skillsDir = new URL("../../../skills/", import.meta.url);

describe("officeSkills", () => {
  const skills = officeSkills();

  it("has one skill for all files and one per format, each named after its folder", () => {
    expect(skills.map((s) => s.name)).toEqual(["office-files", "office-excel", "office-word", "office-powerpoint", "office-csv", "office-pdf"]);
    for (const skill of skills) {
      expect(skill.content.startsWith(`---\nname: ${skill.name}\ndescription: `)).toBe(true);
      expect(skill.description.length).toBeLessThan(1024);
      expect(skill.content).toContain("npx -y @vatsonai/office-mcp");
    }
  });

  it("keeps each format to its own part of the guide", () => {
    const by = Object.fromEntries(skills.map((s) => [s.name, s.content]));
    expect(by["office-excel"]).toContain("## Workbooks");
    expect(by["office-excel"]).not.toContain("## Decks");
    expect(by["office-powerpoint"]).toContain("## Decks");
    expect(by["office-word"]).toContain("## Documents");
    expect(by["office-csv"]).toContain("## CSV");
    expect(by["office-pdf"]).toContain("## PDF");
  });

  it("matches the files in skills/ (run pnpm skills:write after a guide change)", () => {
    const folders = readdirSync(skillsDir, { withFileTypes: true }).filter((d) => d.isDirectory()).map((d) => d.name).sort();
    expect(folders).toEqual(skills.map((s) => s.name).sort());
    for (const skill of skills) {
      expect(readFileSync(new URL(`${skill.name}/SKILL.md`, skillsDir), "utf8")).toBe(skill.content);
      const refs = new URL(`${skill.name}/references/`, skillsDir);
      const onDisk = existsSync(refs) ? readdirSync(refs).sort() : [];
      expect(onDisk).toEqual(skill.files.map((f) => f.path.replace("references/", "")).sort());
      for (const file of skill.files) expect(readFileSync(new URL(`${skill.name}/${file.path}`, skillsDir), "utf8")).toBe(file.content);
    }
  });

  it("links every playbook of a format from its skill, and every playbook from office-files", () => {
    const by = Object.fromEntries(skills.map((s) => [s.name, s]));
    for (const p of officePlaybooks()) {
      expect(by[p.skill]?.content).toContain(`(references/${p.name}.md)`);
      expect(by[p.skill]?.files.map((f) => f.path)).toContain(`references/${p.name}.md`);
      expect(by["office-files"]?.content).toContain(`(references/${p.name}.md)`);
    }
    expect(by["office-csv"]?.files).toEqual([]);
    expect(by["office-pdf"]?.files).toEqual([]);
  });
});

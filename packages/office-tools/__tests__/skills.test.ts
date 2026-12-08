import { readFileSync, readdirSync } from "node:fs";
import { describe, expect, it } from "vitest";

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
    }
  });
});

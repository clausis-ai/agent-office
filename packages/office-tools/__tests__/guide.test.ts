import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";

import { EVE_GUIDE_HOST, officeGuide } from "../src/guide";
import { TOOL_NAMES } from "../src/schemas";

const skillPath = new URL("../../eve-office/extension/skills/office-files/SKILL.md", import.meta.url);

describe("officeGuide", () => {
  it("is the eve skill text for the eve host", () => {
    const skill = readFileSync(skillPath, "utf8");
    const body = skill.slice(skill.indexOf("---", 3) + 3).replace(/^\n+/, "");
    expect(officeGuide(EVE_GUIDE_HOST)).toBe(body);
  });

  it("names no eve paths in the generic text", () => {
    const text = officeGuide();
    expect(text).not.toMatch(/sandbox|\.eve\/|\bmount|`office\/`/);
    expect(text).toContain("`read_text`");
    expect(text).toContain("## Workbooks");
  });

  it("names every tool, and says how many there are", () => {
    const text = officeGuide();
    for (const name of TOOL_NAMES) expect(text).toContain(`\`${name}\``);
    expect(text).toContain("You have eleven tools");
  });
});

import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterAll, describe, expect, it } from "vitest";

import { runCreateDeck, runCreateDocument, runCreateWorkbook } from "../src/create";
import { runEditDeck, runEditDocument, runEditWorkbook } from "../src/edit";
import { folderHost } from "../src/host";
import { compactJson, editTarget, officePlaybooks, playbookMarkdown } from "../src/playbooks";

// Every example in a playbook is a real call: it must build with no ERROR or
// WARN finding, and every example edit must apply to the file it names.

const out = mkdtempSync(join(tmpdir(), "office-playbooks-"));
const host = folderHost({ outDir: out, cwd: out });
afterAll(() => rmSync(out, { recursive: true, force: true }));

const playbooks = officePlaybooks();

describe("playbooks", () => {
  it("have unique names, a title, a when line and a body", () => {
    const names = playbooks.map((p) => p.name);
    expect(new Set(names).size).toBe(names.length);
    for (const p of playbooks) {
      expect(p.name).toMatch(/^[a-z][a-z-]+$/);
      expect(p.title.length).toBeGreaterThan(5);
      expect(p.when.length).toBeGreaterThan(20);
      expect(p.body.length).toBeGreaterThan(300);
      if (p.edit?.on) expect(names).toContain(p.edit.on);
    }
  });

  for (const p of playbooks.filter((x) => x.example)) {
    it(`builds the example of ${p.name} with no findings`, async () => {
      const ex = p.example!;
      const result =
        ex.tool === "create_workbook"
          ? await runCreateWorkbook({ filename: ex.filename, spec: ex.spec }, host, { recalc: "never" })
          : ex.tool === "create_document"
            ? await runCreateDocument({ filename: ex.filename, spec: ex.spec }, host)
            : await runCreateDeck({ filename: ex.filename, spec: ex.spec }, host);
      expect(result.ok, result.summary).toBe(true);
      expect(result.findings.map((f) => `${f.severity} ${f.rule ?? ""} ${f.path}: ${f.message}`)).toEqual([]);
    }, 60_000);
  }

  for (const p of playbooks.filter((x) => x.edit)) {
    it(`applies the example edit of ${p.name}`, async () => {
      const edit = p.edit!;
      const path = join(out, editTarget(p, playbooks)!);
      const input = { path, plan: edit.plan, dryRun: true };
      const result =
        edit.tool === "edit_workbook" ? await runEditWorkbook(input as never, host) : edit.tool === "edit_document" ? await runEditDocument(input as never, host) : await runEditDeck(input as never, host);
      expect(result.ok, result.ok ? "" : `${result.error} ${result.candidates.join("; ")}`).toBe(true);
    }, 60_000);
  }

  it("renders each playbook as Markdown with its example", () => {
    for (const p of playbooks) {
      const md = playbookMarkdown(p, playbooks);
      expect(md.startsWith(`# ${p.title}\n`)).toBe(true);
      if (p.example) expect(md).toContain("## Example\n");
      if (p.edit) expect(md).toContain("## Example edit\n");
    }
  });

  it("keeps short JSON on one line", () => {
    expect(compactJson({ a: [1, 2], b: { c: "d" } })).toBe('{"a":[1,2],"b":{"c":"d"}}');
    expect(compactJson({ a: "x".repeat(120) }).split("\n").length).toBe(3);
  });
});

import { readText } from "@vatsonai/office-read";
import { EXAMPLE_DECK_SPEC, EXAMPLE_DOCUMENT_SPEC, EXAMPLE_WORKBOOK_SPEC } from "@vatsonai/office-spec";
import { beforeEach, describe, expect, it } from "vitest";

import extension from "../extension/extension";
import type { EditToolOutput } from "@vatsonai/office-tools";
import createDeck from "../extension/tools/create_deck";
import createDocument from "../extension/tools/create_document";
import createWorkbook from "../extension/tools/create_workbook";
import editDeck from "../extension/tools/edit_deck";
import editDocument from "../extension/tools/edit_document";
import editWorkbook from "../extension/tools/edit_workbook";
import { fakeContext, fakeSandbox, type FakeSandbox } from "./helpers";

type Tool = { execute: (input: never, ctx: never) => Promise<unknown>; toModelOutput: (output: never) => { type: string; value: unknown }; inputSchema: { safeParse: (v: unknown) => { success: boolean } } };
const call = async (tool: unknown, input: unknown, sandbox: FakeSandbox) => {
  const t = tool as Tool;
  const output = await t.execute(input as never, fakeContext(sandbox));
  return { output: output as EditToolOutput, model: t.toModelOutput(output as never) };
};

let sandbox: FakeSandbox;
beforeEach(() => {
  sandbox = fakeSandbox();
  extension({ recalc: "never" });
});

async function made(tool: unknown, spec: unknown, filename: string): Promise<string> {
  const r = (await (tool as Tool).execute({ filename, spec } as never, fakeContext(sandbox))) as { ok: boolean; file: { path: string } };
  expect(r.ok).toBe(true);
  return r.file.path;
}

describe("edit tools", () => {
  it("edit_document writes a new copy and reports the parts it changed", async () => {
    const path = await made(createDocument, EXAMPLE_DOCUMENT_SPEC, "review");
    const plan = { ops: [{ op: "replace_text", find: "Supplier review 2026", replace: "Supplier review" }] };
    expect((editDocument as unknown as Tool).inputSchema.safeParse({ path, plan }).success).toBe(true);
    const { output, model } = await call(editDocument, { path, plan, filename: "review-v2" }, sandbox);
    expect(output.ok).toBe(true);
    if (!output.ok) return;
    expect(output.path).toBe("/workspace/office/review-v2.docx");
    // The title is in the body and the page header.
    expect(output.parts.changed).toEqual(["word/document.xml", "word/header1.xml"]);
    expect(String(model.value)).toContain("Call preview_file on /workspace/office/review-v2.docx");
    expect(String(model.value)).toMatch(/\d+ parts untouched byte for byte/);
    expect((await readText(sandbox.files.get(output.path!)!)).text).not.toContain("Supplier review 2026");
    // The original is untouched.
    expect((await readText(sandbox.files.get(path)!)).text).toContain("Supplier review 2026");
  });

  it("edits in place and keeps the first original as a backup", async () => {
    const path = await made(createWorkbook, EXAMPLE_WORKBOOK_SPEC, "plan");
    const original = sandbox.files.get(path)!;
    const set = (v: number) => ({ path, inPlace: true, plan: { recalc: "never", ops: [{ op: "set_cell", sheet: "Assumptions", ref: "B3", value: v }] } });
    const first = await call(editWorkbook, set(130), sandbox);
    expect(first.output.ok && first.output.backup).toBe("/workspace/office/plan.bak.xlsx");
    await call(editWorkbook, set(140), sandbox);
    expect(sandbox.files.get("/workspace/office/plan.bak.xlsx")).toEqual(original);
    expect(sandbox.files.get(path)).not.toEqual(original);
  });

  it("a dry run writes nothing and returns the outline", async () => {
    const path = await made(createDeck, EXAMPLE_DECK_SPEC, "deck");
    const before = [...sandbox.files.keys()];
    const { output, model } = await call(editDeck, { path, dryRun: true, plan: { ops: [{ op: "delete_slide", slide: 2 }] } }, sandbox);
    expect(output.ok && output.dryRun).toBe(true);
    expect([...sandbox.files.keys()]).toEqual(before);
    expect(String(model.value)).toContain("Dry run, no file written");
    expect(String(model.value)).toContain("Slide 1");
  });

  it("a missing anchor returns candidates and the outline as an error", async () => {
    const path = await made(createDocument, EXAMPLE_DOCUMENT_SPEC, "review");
    const { output, model } = await call(editDocument, { path, plan: { ops: [{ op: "delete_section", heading: "No such heading" }] } }, sandbox);
    expect(output.ok).toBe(false);
    expect(model.type).toBe("error-text");
    expect(String(model.value)).toContain('No heading "No such heading"');
    expect(String(model.value)).toContain("Nothing was written");
  });

  it("a missing file is an error", async () => {
    const { output } = await call(editWorkbook, { path: "/workspace/none.xlsx", plan: { ops: [{ op: "rename_sheet", sheet: "A", to: "B" }] } }, sandbox);
    expect(output).toMatchObject({ ok: false, error: "No file at /workspace/none.xlsx." });
  });
});

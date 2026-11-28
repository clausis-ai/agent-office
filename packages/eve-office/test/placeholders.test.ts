import { beforeEach, expect, it } from "vitest";

import extension from "../extension/extension";
import createDeck from "../extension/tools/create_deck";
import createDocument from "../extension/tools/create_document";
import createWorkbook from "../extension/tools/create_workbook";
import { fakeContext, fakeSandbox, type FakeSandbox } from "./helpers";

type Tool = { execute: (input: never, ctx: never) => Promise<unknown>; toModelOutput: (output: never) => { type: string; value: unknown } };
const run = async (tool: unknown, input: unknown, sandbox: FakeSandbox) => {
  const t = tool as Tool;
  const output = (await t.execute(input as never, fakeContext(sandbox))) as Record<string, unknown>;
  return { output, text: String(t.toModelOutput(output as never).value) };
};

let sandbox: FakeSandbox;
beforeEach(() => {
  sandbox = fakeSandbox();
  extension({ recalc: "never" });
});

it("the create tools report how many placeholders a file holds", async () => {
  const deck = await run(createDeck, { spec: { title: "Board update", slides: [{ kind: "bullets", title: "Results", bullets: ["Revenue [[amount]] vs [[plan]]"] }] } }, sandbox);
  expect(deck.output.placeholders).toBe(2);
  expect(deck.text).toContain("Placeholders (2): [amount], [plan].");

  const doc = await run(createDocument, { spec: { title: "Policy", blocks: [{ kind: "paragraph", text: ["Limit: ", { text: "amount", placeholder: true }] }] } }, sandbox);
  expect(doc.output.placeholders).toBe(1);
  expect(doc.text).toContain("Placeholders (1)");

  const book = await run(createWorkbook, { spec: { sheets: [{ name: "Plan", cells: [{ ref: "A1", value: 5, placeholder: true, role: "input" }] }] } }, sandbox);
  expect(book.output.placeholders).toBe(1);

  const none = await run(createDeck, { spec: { title: "Plain", slides: [{ kind: "title", title: "Plain" }] } }, sandbox);
  expect(none.output.placeholders).toBe(0);
  expect(none.text).not.toContain("Placeholders (");
});

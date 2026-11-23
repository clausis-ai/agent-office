import { findOfficeTools } from "@vatsonai/office-render";
import { EXAMPLE_DECK_SPEC } from "@vatsonai/office-spec";
import JSZip from "jszip";
import { beforeEach, describe, expect, it } from "vitest";

import extension from "../extension/extension";
import { parseCsv } from "@vatsonai/office-tools";
import createDeck from "../extension/tools/create_deck";
import createWorkbook from "../extension/tools/create_workbook";
import exportPdf from "../extension/tools/export_pdf";
import { fakeContext, fakeSandbox, type FakeSandbox } from "./helpers";

type Tool = { execute: (input: never, ctx: never) => Promise<unknown>; toModelOutput: (output: never) => { type: string; value: unknown } };
const run = async (tool: unknown, input: unknown, sandbox: FakeSandbox) => {
  const t = tool as Tool;
  const output = (await t.execute(input as never, fakeContext(sandbox))) as Record<string, unknown>;
  return { output, model: t.toModelOutput(output as never) };
};
const enc = (s: string) => new TextEncoder().encode(s);

let sandbox: FakeSandbox;
beforeEach(() => {
  sandbox = fakeSandbox();
  extension({ recalc: "never" });
});

describe("parseCsv", () => {
  it("reads quotes, doubled quotes, CRLF, a BOM and a semicolon separator", () => {
    expect(parseCsv('﻿a,b\r\n"x, y","say ""hi"""\r\n')).toEqual([["a", "b"], ["x, y", 'say "hi"']]);
    expect(parseCsv("a;b\n1,5;2\n")).toEqual([["a", "b"], ["1,5", "2"]]);
  });
});

describe("create_workbook rowsFrom", () => {
  const spec = (rowsFrom: string) => ({
    sheets: [{ name: "Data", tables: [{ name: "Orders", at: "A1", columns: [{ header: "Order" }, { header: "Amount", numFmt: "currency" }], rows: [], rowsFrom }] }],
  });

  it("loads the rows from a sandbox CSV, skips a repeated header and keeps ids with leading zeros as text", async () => {
    await sandbox.writeBinaryFile({ path: "/workspace/orders.csv", content: enc("Order,Amount\n007,12.5\n008,-3\n") });
    const { output } = await run(createWorkbook, { filename: "Orders", spec: spec("/workspace/orders.csv") }, sandbox);
    expect(output.ok).toBe(true);
    const zip = await JSZip.loadAsync(sandbox.files.get("/workspace/office/Orders.xlsx")!);
    const sheet = await zip.file("xl/worksheets/sheet1.xml")!.async("string");
    expect(sheet).toContain('<c r="B2"');
    expect(sheet).toMatch(/<c r="B3"[^>]*><v>-3<\/v>/);
    const strings = await zip.file("xl/sharedStrings.xml")!.async("string");
    expect(strings).toContain("<t>007</t>");
    expect(strings).not.toContain("<t>Amount</t><t>Amount</t>");
  });

  it("says which file is missing", async () => {
    const { output, model } = await run(createWorkbook, { spec: spec("/workspace/nope.csv") }, sandbox);
    expect(output.ok).toBe(false);
    expect(String(model.value)).toContain("no file at /workspace/nope.csv");
  });
});

describe("create_deck sandbox images", () => {
  it("embeds an SVG given as a sandbox path, with a PNG fallback", async () => {
    await sandbox.writeBinaryFile({ path: "/workspace/chart.svg", content: enc('<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 40 30" width="40" height="30"><rect width="40" height="30" fill="#0F766E"/></svg>') });
    const deck = { title: "Pics", slides: [{ kind: "imageText", title: "Our site", image: { src: "/workspace/chart.svg", alt: "Green block" }, bullets: ["Opened in March"] }] };
    const { output } = await run(createDeck, { filename: "Pics", spec: deck }, sandbox);
    expect(output.ok).toBe(true);
    const zip = await JSZip.loadAsync(sandbox.files.get("/workspace/office/Pics.pptx")!);
    const media = Object.keys(zip.files).filter((f) => f.startsWith("ppt/media/"));
    expect(media.some((f) => f.endsWith(".svg"))).toBe(true);
    expect(media.some((f) => f.endsWith(".png"))).toBe(true);
    const slide = await zip.file("ppt/slides/slide1.xml")!.async("string");
    expect(slide).toContain('descr="Green block"');
  });
});

describe("export_pdf", () => {
  it("writes office/<name>.pdf from a deck (LibreOffice on this machine, or drawn)", async () => {
    await run(createDeck, { filename: "Review", spec: EXAMPLE_DECK_SPEC }, sandbox);
    const { output, model } = await run(exportPdf, { path: "/workspace/office/Review.pptx", pages: "1-2" }, sandbox);
    expect(output).toMatchObject({ ok: true, pages: 2, file: { path: "/workspace/office/Review.pdf", mediaType: "application/pdf" } });
    const pdf = sandbox.files.get("/workspace/office/Review.pdf")!;
    expect(new TextDecoder().decode(pdf.subarray(0, 5))).toBe("%PDF-");
    expect(String(model.value)).toMatch(/^PDF saved: \/workspace\/office\/Review\.pdf \(2 pages/);
  }, 120_000);

  it("explains a missing file", async () => {
    const { model } = await run(exportPdf, { path: "/workspace/office/none.docx" }, sandbox);
    expect(String(model.value)).toContain("No file at /workspace/office/none.docx");
  });

  it.skipIf(Boolean(findOfficeTools()))("says a workbook needs LibreOffice when there is none", async () => {
    await run(createWorkbook, { filename: "Plan", spec: { sheets: [{ name: "A", cells: [{ ref: "A1", value: 1 }] }] } }, sandbox);
    const { output } = await run(exportPdf, { path: "/workspace/office/Plan.xlsx" }, sandbox);
    expect(output).toMatchObject({ ok: false });
    expect(String(output.error)).toContain("needs LibreOffice");
  });
});

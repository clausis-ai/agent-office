import { buildDeck, buildDocument, buildWorkbook, writeCsv } from "@vatsonai/office-compile";
import { EXAMPLE_DECK_SPEC, EXAMPLE_DOCUMENT_SPEC, EXAMPLE_WORKBOOK_SPEC } from "@vatsonai/office-spec";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { detectKind, type OfficeReadError, readText } from "../src";

async function workbook() {
  const r = await buildWorkbook(EXAMPLE_WORKBOOK_SPEC, { recalc: "never" });
  if (!r.ok) throw new Error(r.feedback);
  return r.bytes;
}
async function deck() {
  const r = await buildDeck(EXAMPLE_DECK_SPEC, { render: "never" });
  if (!r.ok) throw new Error(r.feedback);
  return r.bytes;
}
async function document() {
  const r = await buildDocument(EXAMPLE_DOCUMENT_SPEC);
  if (!r.ok) throw new Error(r.feedback);
  return r.bytes;
}

/** Rewrites one part of a package. */
async function patch(bytes: Uint8Array, part: string, edit: (xml: string) => string, extra: Record<string, string> = {}) {
  const zip = await JSZip.loadAsync(bytes);
  zip.file(part, edit((await zip.file(part)?.async("string")) ?? ""));
  for (const [name, text] of Object.entries(extra)) zip.file(name, text);
  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}

const caught = async (p: Promise<unknown>) => {
  try {
    await p;
  } catch (error) {
    return error as OfficeReadError;
  }
  throw new Error("expected a throw");
};

describe("round trip through our own compilers", () => {
  it("reads a compiled workbook: sheets in order, rows as cells, cached formula values, formats", async () => {
    const r = await readText(await workbook());
    expect(r.kind).toBe("xlsx");
    expect(r.text).toMatch(/^\[Sheet: Assumptions\]/);
    expect(r.text).toContain("Variable cost ratio | 42.0%");
    expect(r.text).toContain("[Sheet: Plan]\nMonth | Units | Revenue | Cost | Profit");
    expect(r.text).toContain("Jan 2026 | 300 | 37500 | 33750 | 3750");
    expect(r.text).toContain("Total | 2175 | 271875");
    // The input cell's note is a cell comment.
    expect(r.text).toContain("[Comment B3: 2025 average price, from the price list]");
    expect(r.hiddenFlags.comments).toBe(true);
    expect(r.truncated).toBe(false);
  });

  it("reads a compiled deck: slides in order, tables as rows, notes, no slide numbers", async () => {
    const r = await readText(await deck());
    expect(r.kind).toBe("pptx");
    expect(r.text).toMatch(/^\[Slide 1\]\nQuarterly business review\nQ3 2026\nNotes: Welcome, agenda\./);
    expect(r.text).toContain("Region | Q2 | Q3 | Change\nCapital | 58.2 | 64.9 | +11.5%");
    expect(r.text).toContain("[Slide 10]\nThank you!");
    expect(r.text).not.toMatch(/^\d+$/m);
    expect(r.hidden).toBe(false);
  });

  it("reads a compiled document: headings, runs, list marks with numbering, table rows", async () => {
    const r = await readText(await document());
    expect(r.kind).toBe("docx");
    expect(r.text).toMatch(/^Supplier review 2026\n\nFindings and next steps/);
    expect(r.text).toContain("Three suppliers cover 82% of spend. Two contracts renew in March");
    expect(r.text).toContain("- Two suppliers missed the agreed quality level\n\n  - Packaging defects");
    expect(r.text).toContain("1. Ask the two renewing suppliers for revised terms\n\n  a. Include delivery time penalties\n\n  b. Include a quality clause\n\n2. Shortlist");
    expect(r.text).toContain("Supplier | Spend (USD) | Share\nNorth Freight | $412,000 | 41%");
    expect(r.hidden).toBe(false);
  });

  it("reads a CSV written by writeCsv, without the byte order mark", async () => {
    const bytes = writeCsv([["Café", 1.5], ["=cmd", "a,b"]], { header: ["Name", "Value"] });
    const r = await readText(bytes);
    expect(r).toMatchObject({ kind: "csv", text: `Name,Value\nCafé,1.5\n'=cmd,"a,b"`, hidden: false });
  });

  it("detects the kind from the bytes, whatever the hint says", async () => {
    expect(detectKind(await workbook())).toBe("xlsx");
    expect(detectKind(await deck())).toBe("pptx");
    expect(detectKind(await document())).toBe("docx");
    expect(detectKind(new TextEncoder().encode("a,b\n1,2"))).toBe("csv");
    expect(detectKind(new Uint8Array([0, 1, 2, 3, 0, 0]))).toBeNull();
    expect((await readText(await document(), { kind: "xlsx" })).kind).toBe("docx");
  });
});

describe("hidden content", () => {
  it("marks hidden sheets, rows and columns, or leaves them out", async () => {
    let bytes = await workbook();
    bytes = await patch(bytes, "xl/workbook.xml", (x) => x.replace(/(<sheet\b[^>]*name="Assumptions")/, '$1 state="hidden"'));
    const sheetPath = "xl/worksheets/sheet2.xml";
    bytes = await patch(bytes, sheetPath, (x) =>
      x.replace(/<row r="3"/, '<row r="3" hidden="1"').replace(/<cols>/, '<cols><col min="2" max="2" width="9" hidden="1" customWidth="1"/>'),
    );
    const marked = await readText(bytes);
    expect(marked.hidden).toBe(true);
    expect(marked.hiddenFlags).toMatchObject({ sheets: true, rows: true, columns: true });
    expect(marked.text).toContain("[Sheet: Assumptions (hidden)]");
    expect(marked.text).toMatch(/^\(hidden row\) Feb 2026 \| \(hidden column\) 325/m);

    const skipped = await readText(bytes, { includeHidden: false });
    expect(skipped.hiddenFlags).toEqual(marked.hiddenFlags);
    expect(skipped.text).not.toContain("Assumptions");
    expect(skipped.text).not.toContain("Feb 2026");
    expect(skipped.text).toContain("Jan 2026 |  | 37500");
  });

  it("marks hidden slides and slide comments", async () => {
    let bytes = await patch(await deck(), "ppt/slides/slide2.xml", (x) => x.replace("<p:sld ", '<p:sld show="0" '));
    bytes = await patch(
      bytes,
      "ppt/slides/_rels/slide3.xml.rels",
      (x) => x.replace("</Relationships>", '<Relationship Id="rIdC1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments/comment1.xml"/></Relationships>'),
      { "ppt/comments/comment1.xml": '<p:cmLst xmlns:p="p"><p:cm authorId="0"><p:text>Check the churn figure</p:text></p:cm></p:cmLst>' },
    );
    const r = await readText(bytes);
    expect(r.hiddenFlags).toMatchObject({ slides: true, comments: true });
    expect(r.text).toContain("[Slide 2 (hidden)]\nResults");
    expect(r.text).toContain("[Comment] Check the churn figure");
    const skipped = await readText(bytes, { includeHidden: false });
    expect(skipped.text).not.toContain("Results\n");
    expect(skipped.text).not.toContain("churn figure");
    expect(skipped.hidden).toBe(true);
  });

  it("marks hidden Word text and comments", async () => {
    const bytes = await patch(
      await document(),
      "word/document.xml",
      (x) => x.replace(/(<w:r>)(<w:t[^>]*>Three suppliers)/, '<w:r><w:rPr><w:vanish/></w:rPr><w:t>Secret margin 9%. </w:t></w:r>$1$2'),
      { "word/comments.xml": '<w:comments xmlns:w="w"><w:comment w:id="0"><w:p><w:r><w:t>Confirm the share</w:t></w:r></w:p></w:comment></w:comments>' },
    );
    const r = await readText(bytes);
    expect(r.hiddenFlags).toMatchObject({ text: true, comments: true });
    expect(r.text).toContain("[hidden text: Secret margin 9%.]Three suppliers");
    expect(r.text).toContain("[Comment] Confirm the share");
    const skipped = await readText(bytes, { includeHidden: false });
    expect(skipped.text).not.toContain("Secret");
    expect(skipped.text).not.toContain("Confirm");
    expect(skipped.text).toContain("Three suppliers");
  });
});

describe("Word tables", () => {
  it("keeps merged cells in their columns and reads nested tables inline", async () => {
    const cell = (text: string, props = "") => `<w:tc>${props ? `<w:tcPr>${props}</w:tcPr>` : ""}<w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
    const nested = `<w:tc><w:tbl><w:tr>${cell("x")}${cell("y")}</w:tr><w:tr>${cell("z")}</w:tr></w:tbl><w:p/></w:tc>`;
    const table =
      `<w:tbl><w:tr>${cell("A", '<w:gridSpan w:val="2"/>')}${cell("B")}</w:tr>` +
      `<w:tr>${cell("C", '<w:vMerge w:val="restart"/>')}${cell("D")}${cell("E")}</w:tr>` +
      `<w:tr>${cell("", "<w:vMerge/>")}${cell("F")}${nested}</w:tr></w:tbl>`;
    const bytes = await patch(await document(), "word/document.xml", (x) => x.replace(/<w:body>/, `<w:body>${table}`));
    const r = await readText(bytes);
    expect(r.text.startsWith("A |  | B\nC | D | E\n | F | x, y; z\n")).toBe(true);
  });
});

describe("limits", () => {
  it("cuts long text at maxChars and says so", async () => {
    const r = await readText(await document(), { maxChars: 200 });
    expect(r.truncated).toBe(true);
    expect(r.text.length).toBeLessThanOrEqual(200);
    expect(r.text).toMatch(/\[truncated: the file has more text\]$/);
  });

  it("refuses too many entries, too large entries and headers that lie", async () => {
    const many = new JSZip();
    for (let i = 0; i < 20; i++) many.file(`f${i}.xml`, "<x/>");
    many.file("word/document.xml", "<w:document/>");
    const manyBytes = await many.generateAsync({ type: "uint8array" });
    expect((await caught(readText(manyBytes, { limits: { maxEntries: 10 } }))).code).toBe("too_large");

    const big = new JSZip();
    big.file("word/document.xml", "<w:document>" + "a".repeat(2_000_000) + "</w:document>", { createFolders: false });
    const bigBytes = await big.generateAsync({ type: "uint8array", compression: "DEFLATE" });
    expect(bigBytes.length).toBeLessThan(100_000);
    expect((await caught(readText(bigBytes, { limits: { maxEntryBytes: 1_000_000 } }))).code).toBe("too_large");
    expect((await caught(readText(bigBytes, { limits: { maxTotalBytes: 1_000_000 } }))).code).toBe("too_large");

    // Shrink the declared size in the central directory (the only entry): inflating stops at the cap.
    const lying = bigBytes.slice();
    const view = new DataView(lying.buffer);
    for (let at = lying.length - 22; at >= 0; at--) {
      if (view.getUint32(at, true) !== 0x06054b50) continue;
      const dir = view.getUint32(at + 16, true);
      view.setUint32(dir + 24, 1000, true);
      break;
    }
    expect((await caught(readText(lying))).code).toBe("too_large");
    expect((await caught(readText(bigBytes, { limits: { maxBytes: 1000 } }))).code).toBe("too_large");
  });

  it("refuses encrypted entries, legacy binary files and other bytes", async () => {
    const zip = new JSZip();
    zip.file("word/document.xml", "<w:document/>", { createFolders: false });
    const bytes = await zip.generateAsync({ type: "uint8array" });
    const view = new DataView(bytes.buffer);
    for (let at = bytes.length - 22; at >= 0; at--) {
      if (view.getUint32(at, true) !== 0x06054b50) continue;
      const dir = view.getUint32(at + 16, true);
      view.setUint16(dir + 8, view.getUint16(dir + 8, true) | 1, true);
      break;
    }
    expect((await caught(readText(bytes))).code).toBe("unsupported");
    expect((await caught(readText(new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1])))).code).toBe("unsupported");
    expect((await caught(readText(new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0, 0, 0, 0])))).code).toBe("unsupported");
    const other = new JSZip();
    other.file("readme.txt", "hi");
    expect((await caught(readText(await other.generateAsync({ type: "uint8array" })))).code).toBe("unsupported");
    const broken = (await workbook()).slice(0, 2000);
    expect((await caught(readText(broken))).code).toBe("corrupt");
  });
});

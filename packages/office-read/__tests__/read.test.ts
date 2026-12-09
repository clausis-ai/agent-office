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
    expect(r.text).toContain("Jan 2026 | 300 | $37,500 | $33,750 | $3,750");
    expect(r.text).toContain("Total | 2,175 | $271,875");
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
    expect(r.text).toMatch(/^# Supplier review 2026\n\nFindings and next steps/);
    expect(r.text).toContain("## What we found");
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
    expect(skipped.text).toContain("Jan 2026 |  | $37,500");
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
    expect(r.text).toContain("[Comment #0: Confirm the share]");
    const skipped = await readText(bytes, { includeHidden: false });
    expect(skipped.text).not.toContain("Secret");
    expect(skipped.text).not.toContain("Confirm");
    expect(skipped.text).toContain("Three suppliers");
  });
});

describe("Word review: tracked changes, comments, numbering", () => {
  const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"';
  /** A package with just the parts given (document body inside w:body). */
  async function docx(body: string, parts: Record<string, string> = {}) {
    const zip = new JSZip();
    zip.file("[Content_Types].xml", '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>');
    zip.file("word/document.xml", `<w:document ${W}><w:body>${body}</w:body></w:document>`);
    for (const [name, text] of Object.entries(parts)) zip.file(name, text);
    return zip.generateAsync({ type: "uint8array" });
  }
  const p = (inner: string, pPr = "") => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ""}${inner}</w:p>`;
  const r = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
  const ins = (text: string, author = "Ana") => `<w:ins w:id="1" w:author="${author}"><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:ins>`;
  const del = (text: string, author = "Ana") => `<w:del w:id="2" w:author="${author}"><w:r><w:delText xml:space="preserve">${text}</w:delText></w:r></w:del>`;

  it("shows insertions and deletions as changes, never as accepted, and names who made them", async () => {
    const bytes = await docx(p(`${r("Pay within ")}${del("14")}${del(" calendar")}${ins("30")}${r(" days.")}`) + p(del("Gifts must be declared.", "Ben"), '<w:rPr><w:del w:id="3" w:author="Ben"/></w:rPr>'));
    const marked = await readText(bytes);
    expect(marked.text).toContain("Pay within [-14 calendar-]{+30+} days.");
    expect(marked.text).toContain("[-Gifts must be declared.-]");
    expect(marked.text).toContain("[Tracked changes by Ana, Ben: 1 insertion shown as {+...+}, 2 deletions shown as [-...-]; none accepted yet]");
    const accepted = await readText(bytes, { changes: "accepted" });
    expect(accepted.text).toBe("Pay within 30 days.");
  });

  it("reads comments where they are anchored, with author, anchored text, state and replies", async () => {
    const body = p(`${r("Report within ")}<w:commentRangeStart w:id="5"/>${r("30 days")}<w:commentRangeEnd w:id="5"/><w:r><w:commentReference w:id="5"/></w:r>${r(".")}`);
    const comments =
      `<w:comments ${W}>` +
      `<w:comment w:id="5" w:author="Ana Park"><w:p w14:paraId="00000001"><w:r><w:t>Too short?</w:t></w:r></w:p></w:comment>` +
      `<w:comment w:id="6" w:author="Ben Ode"><w:p w14:paraId="00000002"><w:r><w:t>Legal says it is fine.</w:t></w:r></w:p></w:comment>` +
      `</w:comments>`;
    const extended = `<w15:commentsEx ${W}><w15:commentEx w15:paraId="00000001" w15:done="1"/><w15:commentEx w15:paraId="00000002" w15:paraIdParent="00000001" w15:done="0"/></w15:commentsEx>`;
    const bytes = await docx(body, { "word/comments.xml": comments, "word/commentsExtended.xml": extended });
    const text = (await readText(bytes)).text;
    expect(text).toBe('Report within 30 days [Comment #5 by Ana Park (resolved) on "30 days": Too short?; reply by Ben Ode: Legal says it is fine.].');
    expect((await readText(bytes, { includeHidden: false })).text).toBe("Report within 30 days.");
  });

  it("numbers list items as Word shows them: level text, start values, styles, shared counters", async () => {
    const lvl = (i: number, fmt: string, text: string, start = 1) => `<w:lvl w:ilvl="${i}"><w:start w:val="${start}"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="${text}"/></w:lvl>`;
    const numbering =
      `<w:numbering ${W}>` +
      `<w:abstractNum w:abstractNumId="1">${lvl(0, "decimal", "%1.")}${lvl(1, "decimal", "%1.%2")}${lvl(2, "lowerLetter", "(%3)")}</w:abstractNum>` +
      `<w:abstractNum w:abstractNumId="2">${lvl(0, "upperRoman", "%1.", 3)}</w:abstractNum>` +
      `<w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>` +
      `<w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>` +
      `<w:num w:numId="3"><w:abstractNumId w:val="2"/></w:num>` +
      `<w:num w:numId="4"><w:abstractNumId w:val="1"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride></w:num>` +
      `</w:numbering>`;
    const styles = `<w:styles ${W}><w:style w:type="paragraph" w:styleId="Clause"><w:name w:val="Clause"/><w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr></w:style><w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/></w:style></w:styles>`;
    const num = (id: number, level: number) => `<w:numPr><w:ilvl w:val="${level}"/><w:numId w:val="${id}"/></w:numPr>`;
    const body =
      p(r("Terms"), '<w:pStyle w:val="Heading2"/>') +
      p(r("Services"), '<w:pStyle w:val="Clause"/>') +
      p(r("Scope"), num(1, 1)) +
      p(r("Detail"), num(1, 2)) +
      p(r("Fees"), num(2, 0)) +
      p(r("Interest"), num(2, 1)) +
      p(r("Third"), num(3, 0)) +
      p(r("Again"), num(4, 0));
    const text = (await readText(await docx(body, { "word/numbering.xml": numbering, "word/styles.xml": styles }))).text;
    expect(text).toBe(["## Terms", "1. Services", "  1.1 Scope", "    (a) Detail", "2. Fees", "  2.1 Interest", "III. Third", "1. Again"].join("\n\n"));
  });
});

describe("workbook cells and formulas", () => {
  it("shows references, formulas next to results, number formats and total rows", async () => {
    const r = await readText(await workbook(), { cells: true });
    expect(r.text).toContain("A3: Unit price | B3: $125");
    expect(r.text).toContain("C2: =B2*UnitPrice -> $37,500");
    expect(r.text).toMatch(/A8: Total \| B8: =SUBTOTAL\(109,MonthlyPlan\[Units\]\) -> 2,175 .* \(total row\)$/m);
  });

  it("says when a total stops short of the rows above it", async () => {
    let bytes = await workbook();
    bytes = await patch(bytes, "xl/worksheets/sheet1.xml", (x) =>
      x.replace("</sheetData>", '<row r="20"><c r="B20"><f>SUM(B3:B4)</f><v>1</v></c></row></sheetData>'),
    );
    const r = await readText(bytes, { cells: true });
    expect(r.text).toContain("B20: =SUM(B3:B4) -> 1 (total row; a sum stops at row 4, so rows 5-19 are not in it)");
  });

  it("moves the references of a shared formula to each cell", async () => {
    const { shiftFormula } = await import("../src/xlsx");
    expect(shiftFormula("SUM(B2:B5)*$C$1+'Q 1'!D3", 1, 2)).toBe("SUM(D3:D6)*$C$1+'Q 1'!F4");
    expect(shiftFormula('IF(A1="B2",LOG10(A1),0)', 1, 0)).toBe('IF(A2="B2",LOG10(A2),0)');
  });

  it("prints numbers as their format shows them", async () => {
    const { formattedNumberText } = await import("../src/xlsx");
    expect(formattedNumberText("2321201.5", '"$"#,##0')).toBe("$2,321,202");
    expect(formattedNumberText("-1234.5", "#,##0.00;(#,##0.00)")).toBe("(1,234.50)");
    expect(formattedNumberText("1500000", '#,##0.0,,"M"')).toBe("1.5M");
    expect(formattedNumberText("0", '_($* #,##0_);_($* (#,##0);_($* "-"_)')).toBe("$ -");
    expect(formattedNumberText("12.5", "[$€-x-euro2] #,##0.##")).toBe("€ 12.5");
    expect(formattedNumberText("4920.86516612882", "0.0")).toBe("4920.9");
  });
});

describe("deck charts", () => {
  it("reads a chart's title, categories and series", async () => {
    const r = await readText(await deck());
    expect(r.text).toMatch(/\[Chart \([a-z +]+\)[^\]]*\] Categories: [^.]+\. [^:]+: [\d.]+/);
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

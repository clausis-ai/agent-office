import { crc32, deflateSync } from "node:zlib";
import { findOfficeTools, pdfWords, renderToPngs, validatePackage } from "@vatsonai/office-render";
import { type DocumentSpecInput, parseDocumentSpec } from "@vatsonai/office-spec";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { buildDocument, diffWords, markChanges, redlineRunsXml, redlineSpec } from "../src";
import { displaySize, svgSize } from "../src/docx/media";

// Business Word features: tracked changes, comments, contents, bookmarks,
// notes, images with captions, sections, clauses and definitions, redlines.

const tools = findOfficeTools();
const withLibreOffice = it.skipIf(!tools);

/** A solid-colour PNG, w x h pixels. */
export function solidPng(w: number, h: number, rgb: [number, number, number] = [37, 99, 235]): string {
  const row = Buffer.alloc(1 + w * 3);
  for (let x = 0; x < w; x++) row.set(rgb, 1 + x * 3);
  const raw = Buffer.concat(Array.from({ length: h }, () => row));
  const chunk = (type: string, data: Buffer) => {
    const len = Buffer.alloc(4);
    len.writeUInt32BE(data.length);
    const crc = Buffer.alloc(4);
    crc.writeUInt32BE(crc32(Buffer.concat([Buffer.from(type), data])) >>> 0);
    return Buffer.concat([len, Buffer.from(type), data, crc]);
  };
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(w, 0);
  ihdr.writeUInt32BE(h, 4);
  ihdr.set([8, 2, 0, 0, 0], 8);
  const png = Buffer.concat([Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]), chunk("IHDR", ihdr), chunk("IDAT", deflateSync(raw)), chunk("IEND", Buffer.alloc(0))]);
  return `data:image/png;base64,${png.toString("base64")}`;
}

const SVG = `<svg xmlns="http://www.w3.org/2000/svg" width="400" height="200" viewBox="0 0 400 200"><rect width="400" height="200" fill="#e0e7ff"/><rect x="40" y="60" width="60" height="120" fill="#2563eb"/></svg>`;
const svgUri = `data:image/svg+xml;base64,${Buffer.from(SVG).toString("base64")}`;

async function build(input: DocumentSpecInput, opts = {}) {
  const r = await buildDocument(input, opts);
  if (!r.ok) throw new Error(r.feedback);
  expect(r.package.issues).toEqual([]);
  return r;
}

async function parts(bytes: Uint8Array) {
  const zip = await JSZip.loadAsync(bytes);
  const read = async (p: string) => (await zip.file(p)?.async("string")) ?? "";
  return { names: Object.keys(zip.files), read, doc: await read("word/document.xml") };
}

function issues(input: DocumentSpecInput) {
  const r = parseDocumentSpec(input);
  return r.ok ? r.warnings : r.issues;
}

describe("tracked changes", () => {
  const spec: DocumentSpecInput = {
    title: "Supply terms",
    trackChanges: { author: "Anna Kovacs", date: "2026-11-20T09:00:00Z", record: true },
    blocks: [
      { kind: "paragraph", text: [{ text: "Payment is due in " }, { text: "30", del: true }, { text: "45", ins: true }, { text: " days." }] },
      { kind: "paragraph", text: [{ text: "Prices", bold: true, was: { bold: false } }, { text: " are fixed." }] },
      { kind: "paragraph", text: "A new paragraph.", change: "insert" },
      { kind: "heading", level: 1, text: "Removed section", change: "delete" },
      { kind: "paragraph", text: [{ text: "Signed by " }, { text: "the buyer", ins: true, author: "Peter Novak", date: "2026-11-21" }] },
      { kind: "list", style: "number", items: ["Kept", { text: "Added item", change: "insert" }] },
      { kind: "table", columns: ["Item", "Price"], rows: [["A", 1], ["B", 2], ["C", 3]], rowChanges: [null, "insert", "delete"] },
    ],
  };

  it("writes w:ins and w:del runs with author and date, deleted text as w:delText", async () => {
    const { doc, read } = await parts((await build(spec)).bytes);
    expect(doc).toMatch(/<w:del w:id="\d+" w:author="Anna Kovacs" w:date="2026-11-20T09:00:00Z"><w:r><w:delText xml:space="preserve">30<\/w:delText><\/w:r><\/w:del>/);
    expect(doc).toMatch(/<w:ins w:id="\d+" w:author="Anna Kovacs" w:date="2026-11-20T09:00:00Z"><w:r><w:t xml:space="preserve">45<\/w:t><\/w:r><\/w:ins>/);
    expect(doc).toMatch(/<w:ins w:id="\d+" w:author="Peter Novak" w:date="2026-11-21T00:00:00Z"><w:r><w:t xml:space="preserve">the buyer/);
    // Unique ids across every change.
    const ids = [...doc.matchAll(/<w:(?:ins|del|rPrChange) w:id="(\d+)"/g)].map((m) => m[1]);
    expect(new Set(ids).size).toBe(ids.length);
    expect(await read("word/settings.xml")).toContain("<w:trackRevisions/>");
  });

  it("marks a formatting change with the formatting before it", async () => {
    const { doc } = await parts((await build(spec)).bytes);
    expect(doc).toMatch(/<w:rPr><w:b\/><w:bCs\/><w:rPrChange w:id="\d+" w:author="Anna Kovacs"[^>]*><w:rPr><w:b w:val="false"\/><w:bCs w:val="false"\/><\/w:rPr><\/w:rPrChange><\/w:rPr><w:t xml:space="preserve">Prices/);
  });

  it("marks whole paragraphs, headings, list items and table rows, paragraph marks included", async () => {
    const { doc } = await parts((await build(spec)).bytes);
    expect(doc).toMatch(/<w:pPr><w:rPr><w:ins w:id="\d+"[^>]*\/><\/w:rPr><\/w:pPr><w:ins [^>]*><w:r><w:t xml:space="preserve">A new paragraph\./);
    expect(doc).toMatch(/<w:pStyle w:val="Heading1"\/><w:rPr><w:del [^>]*\/><\/w:rPr><\/w:pPr><w:del [^>]*><w:r><w:delText xml:space="preserve">Removed section/);
    expect(doc).toMatch(/<w:numPr>.*?<\/w:numPr>.*?<w:rPr><w:ins [^>]*\/><\/w:rPr><\/w:pPr><w:ins [^>]*><w:r><w:t xml:space="preserve">Added item/);
    expect(doc).toMatch(/<w:trPr>(?:(?!<\/w:trPr>).)*<w:ins [^>]*\/>(?:(?!<\/w:trPr>).)*<\/w:trPr>.*?>B</);
    expect(doc).toMatch(/<w:trPr>(?:(?!<\/w:trPr>).)*<w:del [^>]*\/>(?:(?!<\/w:trPr>).)*<\/w:trPr>.*?<w:delText xml:space="preserve">C</);
  });

  it("leaves the date out when none is given", async () => {
    const { doc } = await parts((await build({ title: "x", trackChanges: { author: "A" }, blocks: [{ kind: "paragraph", text: [{ text: "new", ins: true }] }] })).bytes);
    expect(doc).toMatch(/<w:ins w:id="\d+" w:author="A">/);
    expect(doc).not.toContain("w:date");
  });

  it("asks for an author and rejects a run that is both inserted and deleted", () => {
    expect(issues({ title: "x", blocks: [{ kind: "paragraph", text: [{ text: "new", ins: true }] }] })).toContainEqual(expect.objectContaining({ severity: "error", message: expect.stringContaining("trackChanges.author") }));
    expect(issues({ title: "x", trackChanges: { author: "A" }, blocks: [{ kind: "paragraph", text: [{ text: "x", ins: true, del: true }] }] })).toContainEqual(expect.objectContaining({ severity: "error" }));
    expect(issues({ title: "x", blocks: [{ kind: "table", columns: ["A"], rows: [["1"]], rowChanges: [null, null] }] })).toContainEqual(expect.objectContaining({ path: "blocks[0].rowChanges", severity: "error" }));
  });
});

describe("comments", () => {
  const spec: DocumentSpecInput = {
    title: "Memo",
    comments: [
      { id: "c1", author: "Peter Novak", date: "2026-11-21T10:00:00Z", text: "Please confirm.", replies: [{ author: "Anna Kovacs", text: "Confirmed." }] },
      { id: "c2", author: "Eva Szabo", initials: "ESz", text: "Fixed.", resolved: true },
      { id: "span", author: "Eva Szabo", text: "These two paragraphs repeat each other." },
    ],
    blocks: [
      { kind: "paragraph", text: [{ text: "Revenue grew " }, { text: "12%", comment: "c1" }, { text: " in the quarter." }] },
      { kind: "heading", level: 1, text: "Costs", comment: "c2" },
      { kind: "paragraph", text: [{ text: "First of a pair.", comment: "span" }] },
      { kind: "paragraph", text: [{ text: "Second of a pair.", comment: "span" }] },
    ],
  };

  it("anchors a comment to its runs, with author, initials and date", async () => {
    const { doc, read } = await parts((await build(spec)).bytes);
    expect(doc).toMatch(/<w:commentRangeStart w:id="0"\/><w:commentRangeStart w:id="1"\/><w:r><w:t xml:space="preserve">12%<\/w:t><\/w:r><w:commentRangeEnd w:id="0"\/><w:r><w:commentReference w:id="0"\/><\/w:r><w:commentRangeEnd w:id="1"\/>/);
    const comments = await read("word/comments.xml");
    expect(comments).toMatch(/<w:comment w:id="0" w:initials="PN" w:author="Peter Novak" w:date="2026-11-21T10:00:00.000Z">/);
    // An undated comment carries no date (the library would date it now).
    expect(comments).toMatch(/<w:comment w:id="2" w:initials="ESz" w:author="Eva Szabo">/);
    expect(comments).toContain("Please confirm.");
  });

  it("threads replies and marks resolved threads in commentsExtended", async () => {
    const { read, names } = await parts((await build(spec)).bytes);
    expect(names).toContain("word/commentsExtended.xml");
    const ext = await read("word/commentsExtended.xml");
    const entries = [...ext.matchAll(/<w15:commentEx ([^>]*)\/>/g)].map((m) => m[1]);
    expect(entries).toHaveLength(4);
    expect(entries[1]).toMatch(/w15:paraIdParent="[0-9A-F]{8}"/);
    expect(entries[2]).toContain('w15:done="1"');
  });

  it("spans one range across paragraphs: start at the first anchor, end after the last", async () => {
    const { doc } = await parts((await build(spec)).bytes);
    const start = doc.indexOf('<w:commentRangeStart w:id="3"/>');
    const end = doc.indexOf('<w:commentRangeEnd w:id="3"/>');
    expect(start).toBeGreaterThan(0);
    expect(doc.slice(start, end)).toContain("First of a pair.");
    expect(doc.slice(start, end)).toContain("Second of a pair.");
    expect(doc.match(/<w:commentRangeStart w:id="3"\/>/g)).toHaveLength(1);
  });

  it("rejects an unknown comment id and a comment anchored nowhere", () => {
    const found = issues({ title: "x", comments: [{ id: "a", author: "A", text: "t" }], blocks: [{ kind: "paragraph", text: [{ text: "x", comment: "b" }] }] });
    expect(found).toContainEqual(expect.objectContaining({ path: "blocks[0].text[0].comment", severity: "error" }));
    expect(found).toContainEqual(expect.objectContaining({ path: "comments[0]", severity: "error" }));
  });
});

describe("contents, bookmarks and notes", () => {
  const spec: DocumentSpecInput = {
    title: "Annual report",
    lang: "en-GB",
    blocks: [
      { kind: "toc", levels: 2 },
      { kind: "heading", level: 1, text: "Summary", bookmark: "summary" },
      { kind: "paragraph", text: [{ text: "Sales rose", footnote: "Unaudited figures." }, { text: " in every region.", endnote: "Method in the appendix." }] },
      { kind: "heading", level: 2, text: "Regions" },
      { kind: "heading", level: 3, text: "Not listed" },
      { kind: "paragraph", text: "Body." },
      { kind: "pageBreak" },
      { kind: "heading", level: 1, text: "Outlook" },
      { kind: "paragraph", text: "Body." },
    ],
  };

  it("pre-fills the contents with the headings and estimated page numbers, and asks Word to update fields on open", async () => {
    const { doc, read } = await parts((await build(spec)).bytes);
    expect(doc).toContain('<w:docPartGallery w:val="Table of Contents"/>');
    expect(doc).toContain("TOC \\h \\o &quot;1-2&quot;");
    const toc = doc.slice(doc.indexOf("<w:sdt>"), doc.indexOf("</w:sdt>"));
    expect(toc).toContain("Summary");
    expect(toc).toContain("Regions");
    expect(toc).not.toContain("Not listed");
    // Page numbers written into the PAGEREF fields: Outlook is on page 2.
    expect(toc).toMatch(/PAGEREF[^<]*<\/w:instrText>.*?<w:t[^>]*>1<\/w:t>/);
    expect(toc).toMatch(/Outlook.*PAGEREF.*?<w:t[^>]*>2<\/w:t>/);
    expect(await read("word/settings.xml")).toContain("<w:updateFields/>");
    expect(doc).toMatch(/<w:pStyle w:val="TOCHeading"\/>.*?Contents/);
  });

  it("names the contents in the document language", async () => {
    const { doc } = await parts((await build({ ...spec, lang: "hu-HU" })).bytes);
    expect(doc).toContain("Tartalomjegyzék");
  });

  it("puts a named bookmark around the heading", async () => {
    const { doc } = await parts((await build(spec)).bytes);
    expect(doc).toMatch(/<w:bookmarkStart w:name="summary" w:id="\d+"\/><w:r><w:t xml:space="preserve">Summary<\/w:t><\/w:r><w:bookmarkEnd/);
    expect(issues({ title: "x", blocks: [{ kind: "paragraph", text: "a", bookmark: "dup" }, { kind: "paragraph", text: "b", bookmark: "dup" }] })).toContainEqual(expect.objectContaining({ severity: "error", path: "blocks[1].bookmark" }));
    expect(parseDocumentSpec({ title: "x", blocks: [{ kind: "paragraph", text: "a", bookmark: "1 bad name" }] }).ok).toBe(false);
  });

  it("writes footnotes and endnotes with their marks after the run", async () => {
    const { doc, read } = await parts((await build(spec)).bytes);
    expect(doc).toMatch(/Sales rose<\/w:t><\/w:r><w:r><w:rPr><w:rStyle w:val="FootnoteReference"\/><\/w:rPr><w:footnoteReference w:id="1"\/>/);
    expect(doc).toMatch(/<w:endnoteReference w:id="1"\/>/);
    expect(await read("word/footnotes.xml")).toContain("Unaudited figures.");
    expect(await read("word/endnotes.xml")).toContain("Method in the appendix.");
  });

  it("leaves no updateFields in a document without contents", async () => {
    const { read } = await parts((await build({ title: "x", blocks: [{ kind: "paragraph", text: "a" }] })).bytes);
    expect(await read("word/settings.xml")).not.toContain("updateFields");
  });
});

describe("images and captions", () => {
  it("places a PNG inline at the asked width with alt text and a numbered caption", async () => {
    const r = await build({
      title: "Figures",
      blocks: [
        { kind: "image", src: solidPng(800, 400), alt: "Revenue by month, rising", width: 50, caption: "Revenue by month" },
        { kind: "image", src: solidPng(200, 100), alt: "Small mark", caption: "A second figure" },
      ],
    });
    const { doc, names } = await parts(r.bytes);
    expect(names.filter((n) => n.startsWith("word/media/"))).toHaveLength(2);
    expect(doc).toMatch(/<wp:docPr id="\d+" name="Revenue by month, rising" descr="Revenue by month, rising"/);
    // Letter, 1 inch margins: 6.5 in of text; half of it is 3.25 in = 2 971 800 EMU.
    const cx = Number(/<wp:extent cx="(\d+)" cy="(\d+)"\/>/.exec(doc)![1]);
    expect(Math.abs(cx - 2_971_800)).toBeLessThan(10_000);
    expect(doc).toMatch(/<w:pStyle w:val="Caption"\/>.*?Figure .*?SEQ Figure.*?<w:t[^>]*>1<\/w:t>.*?: .*?Revenue by month/);
    expect(doc).toMatch(/SEQ Figure.*?<w:t[^>]*>2<\/w:t>/s);
  });

  it("puts the number first in Hungarian captions", async () => {
    const { doc } = await parts((await build({ title: "Ábrák", lang: "hu-HU", blocks: [{ kind: "image", src: solidPng(10, 10), alt: "Jel", caption: "Bevétel" }] })).bytes);
    expect(doc).toMatch(/SEQ ábra.*?<w:t[^>]*>1<\/w:t>.*?\. ábra: .*?Bevétel/);
  });

  it("keeps an SVG with a PNG fallback drawn from it", async () => {
    const { doc, names } = await parts((await build({ title: "Chart", blocks: [{ kind: "image", src: svgUri, alt: "Bar chart" }] })).bytes);
    expect(names.some((n) => /^word\/media\/.*\.svg$/.test(n))).toBe(true);
    expect(names.some((n) => /^word\/media\/.*\.png$/.test(n))).toBe(true);
    expect(doc).toContain("asvg:svgBlip");
  });

  it("never draws an image wider than the text or taller than most of the page", () => {
    expect(displaySize({ width: 4000, height: 1000 }, { width: 624, height: 864 })).toEqual({ width: 624, height: 156 });
    const tall = displaySize({ width: 500, height: 5000 }, { width: 624, height: 864 });
    expect(tall.height).toBeLessThanOrEqual(Math.round(864 * 0.7));
    expect(svgSize('<svg viewBox="0 0 300 150" width="600">')).toEqual({ width: 600, height: 300 });
  });

  it("leaves a labelled placeholder and a finding for an image it cannot use", async () => {
    const r = await build({ title: "x", blocks: [{ kind: "image", src: "https://example.com/a.png", alt: "Logo" }] });
    expect(r.warnings).toContainEqual(expect.objectContaining({ path: "blocks[0].src", severity: "warning" }));
    expect((await parts(r.bytes)).doc).toContain("[Image: Logo]");
    const resolved = await build({ title: "x", blocks: [{ kind: "image", src: "asset:logo", alt: "Logo" }] }, { resolveImage: async () => ({ dataUri: solidPng(20, 20) }) });
    expect(resolved.warnings).toEqual([]);
  });
});

describe("sections, headers and footers", () => {
  const spec: DocumentSpecInput = {
    title: "Plan",
    header: "Plan 2027",
    footer: "Internal",
    firstPage: { footer: "Cover" },
    blocks: [
      { kind: "paragraph", text: "Portrait body." },
      { kind: "section", orientation: "landscape", header: "Appendix A" },
      { kind: "table", columns: ["A", "B", "C", "D", "E", "F", "G", "H", "I"], rows: [[1, 2, 3, 4, 5, 6, 7, 8, 9]] },
      { kind: "section", orientation: "portrait" },
      { kind: "paragraph", text: "Back to portrait." },
    ],
  };

  it("cuts the body into sections with their own orientation and headers", async () => {
    const r = await build(spec);
    expect(r.warnings).toEqual([]);
    const { doc, read } = await parts(r.bytes);
    const sects = [...doc.matchAll(/<w:sectPr>.*?<\/w:sectPr>/g)].map((m) => m[0]);
    expect(sects).toHaveLength(3);
    expect(sects[0]).toContain("<w:titlePg/>");
    expect(sects[0]).toContain('w:type="first"');
    expect(sects[1]).toMatch(/<w:pgSz w:w="15840" w:h="12240" w:orient="landscape"\/>/);
    expect(sects[2]).toContain('w:orient="portrait"');
    // The landscape table spans the landscape text width (11 in - 2 in = 9 in).
    expect(doc).toMatch(/<w:tblW w:type="dxa" w:w="12960"\/>/);
    const headers = await Promise.all([1, 2, 3, 4].map((n) => read(`word/header${n}.xml`)));
    expect(headers.join()).toContain("Appendix A");
    // The third section keeps the second's header.
    expect(headers.filter((h) => h.includes("Appendix A"))).toHaveLength(2);
    const footers = await Promise.all([1, 2, 3, 4, 5].map((n) => read(`word/footer${n}.xml`)));
    expect(footers.join()).toContain("Cover");
  });
});

describe("clauses and definitions", () => {
  it("numbers clauses 1, 1.1, 1.1.1 and continues them through the document", async () => {
    const { doc, read } = await parts(
      (
        await build({
          title: "Terms",
          blocks: [
            { kind: "list", style: "clauses", items: ["Scope", { text: "Work", level: 1 }, { text: "Monthly", level: 2 }] },
            { kind: "paragraph", text: "Between." },
            { kind: "list", style: "clauses", items: ["Payment"] },
            { kind: "list", style: "clauses", restart: true, items: ["Schedule item"] },
          ],
        })
      ).bytes,
    );
    const numbering = await read("word/numbering.xml");
    expect(numbering).toMatch(/<w:lvl w:ilvl="1"[^>]*>.*?<w:isLgl\/>.*?<w:lvlText w:val="%1\.%2"\/>/);
    expect(numbering).toMatch(/<w:lvlText w:val="%1\.%2\.%3"\/>/);
    const numIds = [...doc.matchAll(/<w:numId w:val="(\d+)"\/>/g)].map((m) => m[1]);
    expect(numIds).toHaveLength(5);
    expect(new Set(numIds.slice(0, 4)).size).toBe(1);
    expect(numIds[4]).not.toBe(numIds[0]);
  });

  it("keeps nesting to one level outside clauses", () => {
    expect(parseDocumentSpec({ title: "x", blocks: [{ kind: "list", items: ["a", { text: "b", level: 1 }, { text: "c", level: 2 }] }] }).ok).toBe(false);
  });

  it("sets definitions as bold terms with the meaning at a shared tab", async () => {
    const { doc } = await parts((await build({ title: "x", blocks: [{ kind: "definitions", items: [{ term: "Quarter", text: "Three months." }, { term: "Margin", text: [{ text: "Profit", italic: true }, " over revenue."] }] }] })).bytes);
    expect(doc).toMatch(/<w:pStyle w:val="Definition"\/>.*?<w:tab w:val="left" w:pos="(\d+)"\/>.*?<w:ind w:left="\1" w:hanging="\1"\/>.*?<w:b\/>.*?Quarter.*?<w:tab\/>.*?Three months\./);
  });
});

describe("redlines", () => {
  const v1: DocumentSpecInput = {
    title: "Service agreement",
    blocks: [
      { kind: "heading", level: 1, text: "Payment" },
      { kind: "paragraph", text: "Invoices are payable within 30 days of receipt." },
      { kind: "paragraph", text: "Late payment carries interest." },
      { kind: "list", style: "clauses", items: ["Scope", { text: "Support on working days.", level: 1 }] },
      { kind: "table", columns: ["Service", "Fee"], rows: [["Support", 100], ["Hosting", 50]] },
    ],
  };
  const v2: DocumentSpecInput = {
    title: "Service agreement",
    blocks: [
      { kind: "heading", level: 1, text: "Payment" },
      { kind: "paragraph", text: ["Invoices are payable within 45 business days of receipt.", { text: " No set-off.", bold: true }] },
      { kind: "list", style: "clauses", items: ["Scope", { text: "Support on all days.", level: 1 }, { text: "Response within one hour.", level: 1 }] },
      { kind: "table", columns: ["Service", "Fee"], rows: [["Support", 120], ["Hosting", 50]] },
      { kind: "paragraph", text: "This agreement replaces earlier ones." },
    ],
  };

  it("diffs words, joining a change across a lone space", () => {
    expect(diffWords("payable within 30 days", "payable within 45 business days")).toEqual([
      { op: "equal", text: "payable within " },
      { op: "delete", text: "30 " },
      { op: "insert", text: "45 business " },
      { op: "equal", text: "days" },
    ]);
    expect(diffWords("a b c", "a b c")).toEqual([{ op: "equal", text: "a b c" }]);
    // Times, amounts and clause numbers change whole; a full stop after them stays apart.
    expect(diffWords("from 9:00 to EUR 2,000.", "from 8:00 to EUR 2,450.")).toEqual([
      { op: "equal", text: "from " },
      { op: "delete", text: "9:00 " },
      { op: "insert", text: "8:00 " },
      { op: "equal", text: "to EUR " },
      { op: "delete", text: "2,000" },
      { op: "insert", text: "2,450" },
      { op: "equal", text: "." },
    ]);
  });

  it("builds a redline spec: word changes inside paragraphs, whole blocks in and out", () => {
    const a = parseDocumentSpec(v1);
    const b = parseDocumentSpec(v2);
    if (!a.ok || !b.ok) throw new Error("spec");
    const { spec, stats } = redlineSpec(a.spec, b.spec, { author: "Legal team", date: "2026-11-22" });
    expect(spec.trackChanges).toEqual({ author: "Legal team", date: "2026-11-22" });
    const para = spec.blocks[1];
    expect(para).toMatchObject({ kind: "paragraph" });
    const runs = (para as { text: { text: string; ins?: boolean; del?: boolean; bold?: boolean }[] }).text;
    expect(runs.find((r) => r.del)?.text).toBe("30 ");
    expect(runs.filter((r) => r.ins).map((r) => r.text)).toContain("45 business ");
    expect(runs.find((r) => r.text.includes("No set-off"))).toMatchObject({ ins: true, bold: true });
    // The new bold sentence is one insertion; the old full stop stays where it was, unchanged.
    expect(runs.filter((r) => r.ins && !r.bold).map((r) => r.text)).toEqual(["45 business "]);
    expect(runs.some((r) => "was" in r)).toBe(false);
    expect(spec.blocks[2]).toMatchObject({ kind: "paragraph", change: "delete" });
    expect(spec.blocks[3]).toMatchObject({ kind: "list", style: "clauses" });
    expect((spec.blocks[3] as { items: unknown[] }).items).toHaveLength(3);
    expect(spec.blocks[4]).toMatchObject({ kind: "table", rowChanges: ["delete", "insert", null] });
    expect(spec.blocks[5]).toMatchObject({ kind: "paragraph", change: "insert" });
    expect(stats).toMatchObject({ modified: 2, titleChanged: false });
    expect(stats.inserted).toBeGreaterThanOrEqual(3);
    expect(stats.deleted).toBeGreaterThanOrEqual(2);
  });

  it("compiles the redline to a valid package Word can accept or reject", async () => {
    const r = await markChanges(v1, v2, { author: "Legal team", date: "2026-11-22T08:00:00Z" });
    if (!r.ok) throw new Error(r.feedback);
    expect((await validatePackage(r.bytes, "docx")).issues).toEqual([]);
    const { doc } = await parts(r.bytes);
    expect(doc).toMatch(/<w:del [^>]*w:author="Legal team"[^>]*><w:r><w:delText xml:space="preserve">30 <\/w:delText>/);
    expect(doc).toContain("Response within one hour.");
  });

  it("reports which version is broken", async () => {
    const r = await markChanges({ title: "x", blocks: [] }, v2, { author: "A" });
    expect(r).toMatchObject({ ok: false, stage: "old" });
  });

  it("writes redline runs as XML for in-place edits, keeping the run properties", () => {
    const { xml, nextId } = redlineRunsXml("Net 30 days", "Net 45 days", { author: "A & B", rPr: "<w:rPr><w:b/></w:rPr>", firstId: 7 });
    expect(xml).toBe(
      '<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">Net </w:t></w:r>' +
        '<w:del w:id="7" w:author="A &amp; B"><w:r><w:rPr><w:b/></w:rPr><w:delText xml:space="preserve">30 </w:delText></w:r></w:del>' +
        '<w:ins w:id="8" w:author="A &amp; B"><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">45 </w:t></w:r></w:ins>' +
        '<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">days</w:t></w:r>',
    );
    expect(nextId).toBe(9);
  });
});

describe("renders in LibreOffice (LOOK)", () => {
  withLibreOffice("shows the contents, notes, captions, clause numbers and a landscape page", async () => {
    const r = await build({
      title: "Operations report",
      lang: "en-GB",
      header: "Operations",
      comments: [{ id: "c1", author: "Peter Novak", text: "Check." }],
      trackChanges: { author: "Anna Kovacs" },
      blocks: [
        { kind: "toc" },
        { kind: "heading", level: 1, text: "Summary" },
        { kind: "paragraph", text: [{ text: "Revenue grew", comment: "c1", footnote: "Management accounts." }, { text: " a lot", del: true }, { text: " 12%", ins: true }, " this quarter."] },
        { kind: "image", src: solidPng(400, 200), alt: "Block", caption: "Revenue", width: 40 },
        { kind: "list", style: "clauses", items: ["Scope", { text: "Work", level: 1 }, { text: "Monthly", level: 2 }] },
        { kind: "section", orientation: "landscape" },
        { kind: "heading", level: 1, text: "Appendix" },
        { kind: "table", columns: ["A", "B", "C", "D", "E", "F", "G", "H", "I", "J"], rows: [[1, 2, 3, 4, 5, 6, 7, 8, 9, 10]] },
      ],
    });
    const { pdf } = await renderToPngs(r.bytes, "docx", { tools: tools!, dpi: 30 });
    const pages = await pdfWords(pdf, tools!);
    expect(pages).toHaveLength(2);
    expect(pages[0]!.height).toBeGreaterThan(pages[0]!.width);
    expect(pages[1]!.width).toBeGreaterThan(pages[1]!.height);
    const text = pages.map((p) => p.words.map((w) => w.text).join(" "));
    expect(text[0]).toMatch(/Contents Summary\.* ?1 Appendix\.* ?2/);
    expect(text[0]).toContain("Management accounts.");
    expect(text[0]).toContain("Figure 1: Revenue");
    expect(text[0]).toMatch(/1\.1\.1 Monthly/);
    expect(text[1]).toContain("Appendix");
  });
});

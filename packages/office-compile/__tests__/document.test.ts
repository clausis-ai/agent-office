import { validatePackage } from "@vatsonai/office-render";
import { type DocumentSpecInput, EXAMPLE_DOCUMENT_SPEC } from "@vatsonai/office-spec";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { buildDocument } from "../src";

async function build(input: DocumentSpecInput) {
  const r = await buildDocument(input);
  if (!r.ok) throw new Error(r.feedback);
  return r;
}

async function parts(bytes: Uint8Array) {
  const zip = await JSZip.loadAsync(bytes);
  const names = Object.keys(zip.files).filter((n) => !zip.files[n].dir);
  const read = async (p: string) => (await zip.file(p)?.async("string")) ?? "";
  const all = (await Promise.all(names.map(read))).join("\n");
  return { names, read, all };
}

describe("buildDocument", () => {
  it("compiles the reference spec to a valid package", async () => {
    const r = await build(EXAMPLE_DOCUMENT_SPEC);
    expect(r.package).toMatchObject({ ok: true, kind: "docx", issues: [] });
    expect((await validatePackage(r.bytes, "docx")).issues).toEqual([]);
    expect(r.feedback).toBe("");
  });

  it("returns spec issues instead of throwing", async () => {
    const r = await buildDocument({ title: "x", blocks: [] });
    expect(r.ok).toBe(false);
    if (!r.ok) expect(r.feedback).toContain("blocks");
  });

  it("uses real heading styles, not bold paragraphs", async () => {
    const { read } = await parts((await build(EXAMPLE_DOCUMENT_SPEC)).bytes);
    const doc = await read("word/document.xml");
    const styles = await read("word/styles.xml");
    for (const id of ["Title", "Heading1", "Heading2", "Heading3"]) {
      expect(doc).toContain(`<w:pStyle w:val="${id}"/>`);
      expect(styles).toContain(`w:styleId="${id}"`);
    }
    expect(styles).toMatch(/w:styleId="Heading1"[\s\S]*?<w:keepNext\/>/);
  });

  it("uses Word numbering for lists, nested two levels, restarting per numbered list", async () => {
    const r = await build({
      title: "Lists",
      blocks: [
        { kind: "list", style: "number", items: ["one", { text: "one a", level: 1 }, "two"] },
        { kind: "paragraph", text: "Between" },
        { kind: "list", style: "number", items: ["again one"] },
        { kind: "list", style: "bullet", items: ["dot", { text: "dash", level: 1 }] },
      ],
    });
    const { read } = await parts(r.bytes);
    const doc = await read("word/document.xml");
    const numbering = await read("word/numbering.xml");
    const numPr = [...doc.matchAll(/<w:numPr><w:ilvl w:val="(\d)"\/><w:numId w:val="(\d+)"\/><\/w:numPr>/g)].map((m) => [m[1], m[2]]);
    expect(numPr).toHaveLength(6);
    expect(numPr.map((p) => p[0])).toEqual(["0", "1", "0", "0", "0", "1"]);
    const [first, second, bullets] = [numPr[0][1], numPr[3][1], numPr[4][1]];
    expect(new Set([first, second, bullets]).size).toBe(3);
    expect(numbering).toContain('<w:numFmt w:val="decimal"/>');
    expect(numbering).toContain('<w:numFmt w:val="lowerLetter"/>');
    expect(numbering).toContain('<w:numFmt w:val="bullet"/>');
    // No typed numbers in the text itself.
    expect(doc).not.toMatch(/<w:t[^>]*>\s*\d+\.\s/);
  });

  it("sets the language tag in the style defaults and the core properties", async () => {
    const { read } = await parts((await build({ title: "Bericht", lang: "de-DE", blocks: [{ kind: "paragraph", text: "Hallo" }] })).bytes);
    expect(await read("word/styles.xml")).toMatch(/<w:docDefaults>[\s\S]*<w:lang w:val="de-DE"/);
    expect(await read("docProps/core.xml")).toContain("<dc:language>de-DE</dc:language>");
  });

  it("uses the spec font everywhere and never Calibri", async () => {
    const { all, read } = await parts((await build({ ...EXAMPLE_DOCUMENT_SPEC, font: "Georgia" })).bytes);
    expect(all).not.toContain("Calibri");
    expect(await read("word/styles.xml")).toContain('w:ascii="Georgia"');
    expect(await read("word/theme/theme1.xml")).toContain('<a:latin typeface="Georgia"/>');
  });

  it("has no author, creator, tool name or generated-by text in its metadata", async () => {
    const { read, names } = await parts((await build(EXAMPLE_DOCUMENT_SPEC)).bytes);
    const meta = (await Promise.all(names.filter((n) => n.startsWith("docProps/")).map(read))).join("\n");
    expect(meta).not.toMatch(/<dc:creator|<cp:lastModifiedBy|<Application|generated|docx|un-named/i);
    expect(meta).toContain("<dc:title>Supplier review 2026</dc:title>");
  });

  it("lays out pages: size, orientation, header and footer", async () => {
    const letter = await parts((await build({ title: "T", blocks: [{ kind: "paragraph", text: "x" }] })).bytes);
    expect(await letter.read("word/document.xml")).toContain('<w:pgSz w:w="12240" w:h="15840" w:orient="portrait"/>');
    const wide = await parts(
      (
        await build({ title: "T", page: { size: "A4", orientation: "landscape" }, header: "Top line", footer: "Bottom line", blocks: [{ kind: "paragraph", text: "x" }] })
      ).bytes,
    );
    expect(await wide.read("word/document.xml")).toMatch(/<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"\/>/);
    expect(wide.all).toContain("Top line");
    expect(wide.all).toContain("Bottom line");
  });

  it("writes bold and italic runs, a repeating header row, numbers right-aligned in the locale, and page breaks", async () => {
    const { read } = await parts(
      (
        await build({
          title: "T",
          lang: "de-DE",
          blocks: [
            { kind: "paragraph", text: [{ text: "Fett", bold: true }, " und ", { text: "kursiv", italic: true }] },
            { kind: "pageBreak" },
            { kind: "table", columns: ["Name", "Betrag"], rows: [["A", 1234.5]], caption: "Quelle: Buchhaltung" },
          ],
        })
      ).bytes,
    );
    const doc = await read("word/document.xml");
    expect(doc).toMatch(/<w:b\/>[\s\S]*?<w:t[^>]*>Fett<\/w:t>/);
    expect(doc).toMatch(/<w:i\/>[\s\S]*?<w:t[^>]*>kursiv<\/w:t>/);
    expect(doc).toContain("<w:pageBreakBefore/>");
    expect(doc).toContain("<w:tblHeader/>");
    expect(doc).toMatch(/<w:jc w:val="right"\/>[\s\S]*?1\.234,5/);
    expect(doc).toContain("Quelle: Buchhaltung");
  });
});

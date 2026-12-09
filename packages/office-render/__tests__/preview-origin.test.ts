import JSZip from "jszip";
import { describe, expect, it } from "vitest";

import { fileOrigin, forOrigin, previewFile } from "../src";
import { boldScale, paraLines, type DeckPara } from "../src/preview/deck";
import { checkDocument, parseDocument } from "../src/preview/document";

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"';
const portrait = '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:bottom="1440" w:left="1440" w:right="1440"/>';
const landscape = '<w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/><w:pgMar w:top="1440" w:bottom="1440" w:left="1440" w:right="1440"/>';

/** A .docx with just a body and the styles a title needs. */
async function docx(body: string, app?: string): Promise<Uint8Array> {
  const zip = new JSZip();
  zip.file("[Content_Types].xml", '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>');
  zip.file("word/document.xml", `<w:document ${W}><w:body>${body}</w:body></w:document>`);
  zip.file("word/styles.xml", `<w:styles ${W}><w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:rPr><w:sz w:val="56"/></w:rPr></w:style></w:styles>`);
  if (app) zip.file("docProps/app.xml", `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>${app}</Application></Properties>`);
  return zip.generateAsync({ type: "uint8array" });
}
const p = (text: string, pPr = "") => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ""}<w:r><w:t>${text}</w:t></w:r></w:p>`;
const table = (cols: number, widthTw: number) => {
  const grid = Array.from({ length: cols }, () => `<w:gridCol w:w="${widthTw}"/>`).join("");
  const row = Array.from({ length: cols }, (_, i) => `<w:tc><w:p><w:r><w:t>C${i}</w:t></w:r></w:p></w:tc>`).join("");
  return `<w:tbl><w:tblGrid>${grid}</w:tblGrid><w:tr>${row}</w:tr><w:tr>${row}</w:tr></w:tbl>`;
};

describe("document sections", () => {
  it("measures a table in a landscape section against that section's width, and starts each section on a new page", async () => {
    // 7 columns of 1.25 in: 8.75 in, wider than portrait text (6.5 in), within landscape text (9 in).
    const body =
      p("Intro") +
      `<w:p><w:pPr><w:sectPr>${portrait}</w:sectPr></w:pPr></w:p>` +
      table(7, 1800) +
      `<w:p><w:pPr><w:sectPr>${landscape}</w:sectPr></w:pPr></w:p>` +
      p("After") +
      `<w:sectPr>${portrait}</w:sectPr>`;
    const doc = await parseDocument(await docx(body));
    expect(doc.sections?.map((s) => s.pageW)).toEqual([612, 792, 612]);
    const { findings, pages } = checkDocument(doc);
    expect(findings.find((f) => f.id === "table-too-wide")).toBeUndefined();
    expect(pages).toBe(3);
  });

  it("still flags a table too wide for its own (portrait) section", async () => {
    const doc = await parseDocument(await docx(table(7, 1800) + `<w:sectPr>${portrait}</w:sectPr>`));
    expect(checkDocument(doc).findings.some((f) => f.id === "table-too-wide")).toBe(true);
  });

  it("does not warn about a cover page: a title page that ends with a page break", async () => {
    const body = p("Proposal", '<w:pStyle w:val="Title"/>') + '<w:p><w:r><w:br w:type="page"/></w:r></w:p>' + p("Body text") + `<w:sectPr>${portrait}</w:sectPr>`;
    const { findings, pages } = checkDocument(await parseDocument(await docx(body)));
    expect(pages).toBe(2);
    expect(findings.find((f) => f.id === "near-empty")).toBeUndefined();
  });
});

describe("files the person gave", () => {
  it("tells made files from files another program saved", async () => {
    expect(await fileOrigin(await docx(p("x")))).toBe("made");
    expect(await fileOrigin(await docx(p("x"), "Microsoft Office Word"))).toBe("given");
  });

  it("turns layout findings no edit can fix into info on a given file", async () => {
    const body = table(7, 1800) + `<w:sectPr>${portrait}</w:sectPr>`;
    const made = await previewFile(await docx(body));
    expect(made.origin).toBe("made");
    expect(made.findings.find((f) => f.id === "table-too-wide")?.severity).toBe("error");
    const given = await previewFile(await docx(body, "LibreOffice/24.8"));
    expect(given.origin).toBe("given");
    expect(given.findings.find((f) => f.id === "table-too-wide")?.severity).toBe("info");
  });

  it("keeps findings an edit can fix (a formula error, overflowing text) as they are", () => {
    const f = (id: string) => ({ id, severity: "error" as const, location: "x", message: "m", fix: "f", level: 1 as const });
    const out = forOrigin([f("formula-error"), f("text-overflow"), f("cell-clipped")], "given");
    expect(out.map((x) => [x.id, x.severity])).toEqual([
      ["formula-error", "error"],
      ["text-overflow", "error"],
      ["cell-clipped", "info"],
    ]);
  });
});

describe("deck text with bold labels", () => {
  const para = (runs: { text: string; bold: boolean }[]): DeckPara =>
    ({ text: runs.map((r) => r.text).join(""), runs: runs.map((r) => ({ ...r, sizePt: 16, highlight: false })), sizePt: 16, bold: runs.some((r) => r.bold), marLPt: 0, indentPt: 0, spcBefPt: 0, spcAftPt: 0, lnSpc: 1 }) as DeckPara;

  it("counts only the bold runs as wider, so a line with bold labels stays one line", () => {
    const line = para([
      { text: "Impact: ", bold: true },
      { text: "Medium  ", bold: false },
      { text: "Likelihood: ", bold: true },
      { text: "Medium  ", bold: false },
      { text: "Mitigation: ", bold: true },
      { text: "Fuel surcharge clause in all new contracts  ", bold: false },
      { text: "Owner: ", bold: true },
      { text: "CFO", bold: false },
    ]);
    expect(boldScale(line)).toBeGreaterThan(1);
    expect(boldScale(line)).toBeLessThan(1.04);
    expect(paraLines(line, 10.92 * 72)).toBe(1);
    const allBold = para([{ text: line.text, bold: true }]);
    expect(paraLines(allBold, 10.92 * 72)).toBe(2);
  });
});

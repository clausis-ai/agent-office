import { describe, expect, it } from "vitest";
import { findOfficeTools, renderToPngs, scanWorkbookLayout, workbookLayoutScan, workbookTextCells, type PdfPage } from "../src";
import { buildXlsx, toBytes, type FixtureCell } from "./fixtures";

const tools = findOfficeTools();
const SHEET = "xl/worksheets/sheet1.xml";

/** The fixture workbook with its own `<cols>` (A narrow) and any extra sheet XML edits. */
async function workbook(cells: FixtureCell[], cols: string, edit: (xml: string) => string = (x) => x) {
  const zip = await buildXlsx([{ name: "Kintlévőségek", cells }]);
  const xml = await zip.file(SHEET)!.async("string");
  zip.file(SHEET, edit(xml.replace(/<cols>[\s\S]*?<\/cols>/, `<cols>${cols}</cols>`)));
  return zip;
}

const page = (...texts: string[]): PdfPage => ({ width: 595, height: 842, words: texts.map((text) => ({ text, x0: 0, y0: 0, x1: 1, y1: 1 })) });

describe("workbook layout scan (no LibreOffice)", () => {
  it("reads shared (rich, no phonetic) and inline text cells; skips numbers, formulas, hidden sheets/rows/columns", async () => {
    const zip = await workbook(
      [
        { ref: "A1", value: "Ügyfél neve" },
        { ref: "B1", value: 1250 },
        { ref: "C1", formula: '"képlet"&"szöveg"' },
        { ref: "A2", value: "Rejtett sor" },
        { ref: "C3", value: "Rejtett oszlop" },
      ],
      '<col min="3" max="3" width="10" hidden="1"/>',
      (x) => x.replace('<row r="2">', '<row r="2" hidden="1">').replace("</row></sheetData>", '<c r="D3" t="s"><v>0</v></c></row></sheetData>'),
    );
    zip.file(
      "xl/sharedStrings.xml",
      '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><r><t>Fizetési </t></r><r><t xml:space="preserve">határidő &amp; nap</t></r><rPh sb="0" eb="1"><t>X</t></rPh></si></sst>',
    );
    const book = await zip.file("xl/workbook.xml")!.async("string");
    zip.file("xl/workbook.xml", book.replace("</sheets>", '<sheet name="Rejtett" sheetId="9" state="hidden" r:id="rId1"/></sheets>'));
    expect(await workbookTextCells(await toBytes(zip))).toEqual([
      { sheet: "Kintlévőségek", ref: "A1", text: "Ügyfél neve" },
      { sheet: "Kintlévőségek", ref: "D3", text: "Fizetési határidő & nap" },
    ]);
  });

  it("counts words as a multiset: a word clipped in one cell is missing even when another cell draws it", () => {
    const cells = [
      { sheet: "S", ref: "A1", text: "61-90 dana" },
      { sheet: "S", ref: "B1", text: "Rok plaćanja (dana)" },
      { sheet: "S", ref: "C1", text: "Kupac  dana" },
    ];
    const scan = scanWorkbookLayout(cells, [page("61-90", "dana", "Rok", "plaćanja", "("), page("Kupac", "###", "#", "##")]);
    expect(scan.clipped).toEqual([
      { sheet: "S", ref: "B1", word: "(dana)" },
      { sheet: "S", ref: "C1", word: "dana" },
    ]);
    expect(scan.hashes).toBe(2);
  });

  it("clean render: nothing reported", () => {
    const scan = scanWorkbookLayout([{ sheet: "S", ref: "A1", text: "Iznos" }], [page("Iznos", "1.240,50", "€")]);
    expect(scan).toEqual({ clipped: [], hashes: 0 });
  });
});

describe.skipIf(!tools)("workbook layout scan (LibreOffice)", () => {
  it("finds text clipped by a filled neighbour and ### numbers, not text spilling into an empty one", async () => {
    const zip = await workbook(
      [
        { ref: "A1", value: "Fizetési határidő napokban" },
        { ref: "B1", value: "Összeg" },
        { ref: "A3", value: "Átnyúló megjegyzés szövege" },
        { ref: "A5", value: "Tétel" },
        { ref: "B5", value: 31_937_500, style: 1 },
      ],
      '<col min="1" max="1" width="9" customWidth="1"/><col min="2" max="2" width="6" customWidth="1"/>',
    );
    const bytes = await toBytes(zip);
    const out = await renderToPngs(bytes, "xlsx", { tools: tools!, locale: "hu", dpi: 30 });
    const scan = await workbookLayoutScan(bytes, out.pdf, tools!);
    const refs = new Set(scan.clipped.map((c) => c.ref));
    expect(refs.has("A1")).toBe(true);
    expect(refs.has("A3")).toBe(false);
    expect(scan.clipped.find((c) => c.word === "napokban")).toMatchObject({ sheet: "Kintlévőségek", ref: "A1" });
    expect(scan.hashes).toBeGreaterThanOrEqual(1);
  }, 60_000);
});

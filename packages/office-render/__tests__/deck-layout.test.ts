import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { bodyGaps, deckTextBoxes, emptyAreaRatio, nearEmptyPages, offCentreSlides, parseBboxHtml, RULE_MIN_CLEARANCE_PT, ruleClearance, scanDeckLayout, type PdfPage, type TextBox } from "../src";

const PT = 12_700;
const P = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const rel = (id: string, target: string) => `<Relationship Id="${id}" Type="x" Target="${target}"/>`;
const rels = (...r: string[]) => `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${r.join("")}</Relationships>`;
const xfrm = (x: number, y: number, w: number, h: number) => `<a:off x="${x * PT}" y="${y * PT}"/><a:ext cx="${w * PT}" cy="${h * PT}"/>`;
const sp = (text: string, opts: { ph?: string; at?: [number, number, number, number] }) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="2" name="s"/><p:cNvSpPr/><p:nvPr>${opts.ph ?? ""}</p:nvPr></p:nvSpPr><p:spPr>${opts.at ? `<a:xfrm>${xfrm(...opts.at)}</a:xfrm>` : ""}</p:spPr><p:txBody><a:p><a:r><a:t>${text}</a:t></a:r></a:p></p:txBody></p:sp>`;

/** One slide: a title placeholder with no position of its own, a table whose frame is shorter than its rows, a chart; layout gives the title box and a footer. */
async function fixtureDeck(): Promise<Uint8Array> {
  const zip = new JSZip();
  zip.file("ppt/presentation.xml", `<p:presentation ${P}><p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst></p:presentation>`);
  zip.file("ppt/_rels/presentation.xml.rels", rels(rel("rId2", "slides/slide1.xml")));
  const table =
    `<p:graphicFrame><p:xfrm>${xfrm(40, 100, 400, 20)}</p:xfrm><a:graphic><a:graphicData><a:tbl><a:tblGrid><a:gridCol w="${200 * PT}"/><a:gridCol w="${200 * PT}"/></a:tblGrid>` +
    `<a:tr h="${30 * PT}"><a:tc><a:txBody><a:p><a:r><a:t>Feladat</a:t></a:r></a:p></a:txBody></a:tc></a:tr>` +
    `<a:tr h="${30 * PT}"><a:tc><a:txBody><a:p><a:r><a:t>Bevallástervezet</a:t></a:r></a:p></a:txBody></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;
  const chart = `<p:graphicFrame><p:xfrm>${xfrm(500, 100, 300, 200)}</p:xfrm><a:graphic><a:graphicData><c:chart xmlns:c="c" r:id="rId9"/></a:graphicData></a:graphic></p:graphicFrame>`;
  zip.file("ppt/slides/slide1.xml", `<p:sld ${P}><p:cSld><p:spTree>${sp("Átállási ütemterv", { ph: '<p:ph type="title" idx="102"/>' })}${table}${chart}</p:spTree></p:cSld></p:sld>`);
  zip.file("ppt/slides/_rels/slide1.xml.rels", rels(rel("rId1", "../slideLayouts/slideLayout1.xml"), rel("rId9", "../charts/chart1.xml")));
  zip.file("ppt/charts/chart1.xml", `<c:chartSpace xmlns:c="c"><c:tx><c:v>Rejtett sorozatnév</c:v></c:tx></c:chartSpace>`);
  zip.file(
    "ppt/slideLayouts/slideLayout1.xml",
    `<p:sldLayout ${P}><p:cSld><p:spTree>${sp("", { ph: '<p:ph type="title" idx="102"/>', at: [40, 30, 880, 60] })}${sp("Pénzügyi Kontroll Kft.", { at: [40, 500, 600, 20] })}</p:spTree></p:cSld></p:sldLayout>`,
  );
  zip.file("ppt/slideLayouts/_rels/slideLayout1.xml.rels", rels(rel("rId1", "../slideMasters/slideMaster1.xml")));
  zip.file("ppt/slideMasters/slideMaster1.xml", `<p:sldMaster ${P}><p:cSld><p:spTree/></p:cSld></p:sldMaster>`);
  return zip.generateAsync({ type: "uint8array" });
}

const word = (text: string, x0: number, y0: number, x1: number, y1: number) => ({ text, x0, y0, x1, y1 });

describe("deck layout scan (no LibreOffice)", () => {
  it("parses pdftotext -bbox pages", () => {
    const html =
      '<doc><page width="960.0" height="540.0"><word xMin="43.2" yMin="66.2" xMax="105.3" yMax="97.5">Amit</word><word xMin="1" yMin="2" xMax="3" yMax="4">&amp;</word></page>' +
      '<page width="960.0" height="540.0"></page></doc>';
    const pages = parseBboxHtml(html);
    expect(pages).toHaveLength(2);
    expect(pages[0]!.words).toEqual([word("Amit", 43.2, 66.2, 105.3, 97.5), word("&", 1, 2, 3, 4)]);
    expect(pages[1]!.words).toEqual([]);
  });

  it("reads shape boxes: inherited placeholder position, table by its rows, layout footer, chart labels", async () => {
    const [slide] = await deckTextBoxes(await fixtureDeck());
    const find = (token: string) => slide!.find((b) => b.tokens.has(token));
    expect(find("ütemterv")).toMatchObject({ x0: 40, y0: 30, x1: 920, y1: 90, chart: false });
    // Frame says 20 pt high; the two 30 pt rows are what LibreOffice draws.
    expect(find("Bevallástervezet")).toMatchObject({ x0: 40, y0: 100, x1: 440, y1: 160 });
    expect(find("Kontroll")).toMatchObject({ y0: 500, y1: 520 });
    expect(find("Rejtett")).toMatchObject({ chart: true });
  });

  it("finds broken and off-box words, ignores hidden chart text and glyph slop", async () => {
    const slides = await deckTextBoxes(await fixtureDeck());
    const page: PdfPage = {
      width: 960,
      height: 540,
      words: [
        word("Átállási", 40, 60, 140, 92), // 2 pt below the title box: descender slop
        word("ütemterv", 150, 60, 260, 92),
        word("Feladat", 45, 105, 120, 125),
        word("Bevallásterve", 45, 135, 190, 155), // set across two lines
        word("zet", 45, 165, 80, 185), // the rest runs below the table's last row
        word("Pénzügyi", 40, 502, 110, 518),
        word("Kontroll", 115, 502, 180, 518),
        word("Kft.", 185, 502, 210, 518),
      ],
    };
    const scan = scanDeckLayout(slides, [page]);
    expect(scan.brokenWords).toEqual([{ slide: 1, word: "Bevallástervezet" }]);
    // "zet" belongs to no shape's text, so it places nothing; a whole word below the rows does.
    expect(scan.offBox).toEqual([]);
    const spill = scanDeckLayout(slides, [{ ...page, words: [...page.words, word("Feladat", 45, 170, 120, 190)] }]);
    expect(spill.offBox).toEqual([{ slide: 1, word: "Feladat", byPt: 30 }]);
  });

  it("clean page: nothing reported", () => {
    const boxes: TextBox[][] = [[{ x0: 0, y0: 0, x1: 100, y1: 40, tokens: new Set(["Ütemterv"]), chart: false }]];
    expect(scanDeckLayout(boxes, [{ width: 960, height: 540, words: [word("Ütemterv", 2, 2, 80, 38)] }])).toEqual({ brokenWords: [], offBox: [] });
  });
});

describe("bodyGaps", () => {
  // Band 1.5 in .. 6.5 in = 108 pt .. 468 pt.
  const page = (words: ReturnType<typeof word>[]): PdfPage => ({ width: 960, height: 540, words });

  it("measures the empty space above and below the words in the band", () => {
    // Title above the band and the footer below it are ignored.
    const g = bodyGaps(page([word("Cím", 40, 40, 200, 80), word("Hozzáférések", 40, 180, 200, 198), word("Éles", 40, 252, 100, 270), word("Kft.", 40, 500, 80, 512)]), 1.5, 6.5);
    expect(g).toEqual({ topIn: 1, bottomIn: 2.75 });
  });

  it("is null for a band with no words", () => {
    expect(bodyGaps(page([word("Cím", 40, 40, 200, 80)]), 1.5, 6.5)).toBeNull();
  });
});

describe("ruleClearance", () => {
  const page = (words: ReturnType<typeof word>[]): PdfPage => ({ width: 960, height: 540, words });
  // Rule at 100.8 pt (1.4 in), 43.2..108 pt wide: the deck compiler's title rule.
  const rule = { x0: 43.2, x1: 108, y0: 100.8 };

  it("measures from the lowest word above the rule that overlaps it", () => {
    // Words from the LibreOffice render of 'The quarter in three numbers' with the rule 0.05 in under the box.
    const touching = page([word("The", 43.2, 66.2, 92.9, 97.5), word("quarter", 100.6, 66.2, 197, 97.5), word("numbers", 313.5, 66.2, 431.6, 97.5)]);
    expect(ruleClearance(touching, rule)).toBe(3.3);
    expect(ruleClearance(touching, rule)!).toBeLessThan(RULE_MIN_CLEARANCE_PT);
    // The same title set 0.12 in above the rule.
    const clear = page([word("The", 43.2, 61.2, 92.9, 92.5), word("quarter", 100.6, 61.2, 197, 92.5)]);
    expect(ruleClearance(clear, rule)!).toBeGreaterThanOrEqual(RULE_MIN_CLEARANCE_PT);
  });

  it("ignores words beside or below the rule, and returns null when none sits above it", () => {
    expect(ruleClearance(page([word("numbers", 313.5, 66.2, 431.6, 97.5), word("Body", 43.2, 120, 90, 140)]), rule)).toBeNull();
  });
});

describe("offCentreSlides", () => {
  const page = (words: ReturnType<typeof word>[]): PdfPage => ({ width: 960, height: 540, words });
  // Band 1.55..6.75 in = 111.6..486 pt. Three bullets right under the title (the old bullet slide) and the same list centred.
  const top = page([word("Hire", 43, 120, 90, 140), word("Move", 43, 160, 90, 180), word("Agree", 43, 200, 90, 220)]);
  const centred = page([word("Hire", 43, 260, 90, 280), word("Move", 43, 300, 90, 320), word("Agree", 43, 340, 90, 360)]);

  it("flags bullet and two-column slides whose list hangs under the title", () => {
    const hits = offCentreSlides(["bullets", "twoColumn", "bullets"], [top, top, centred]);
    expect(hits.map((h) => [h.slide, h.kind])).toEqual([
      [1, "bullets"],
      [2, "twoColumn"],
    ]);
    expect(hits[0].bottomIn - hits[0].topIn).toBeGreaterThan(1);
  });

  it("leaves other kinds alone (a table or chart may start at the top)", () => {
    expect(offCentreSlides(["table", "chart", "title"], [top, top, top])).toEqual([]);
  });
});

describe("page fill", () => {
  const page = (ys: number[]) => ({ width: 612, height: 800, words: ys.map((y) => ({ text: "w", x0: 72, x1: 90, y0: y, y1: y + 12 })) });
  it("measures the share of empty 20 pt bands and names near-empty pages", () => {
    expect(emptyAreaRatio(page([]))).toBe(1);
    expect(emptyAreaRatio(page([80]))).toBeCloseTo(1 - 1 / 40);
    expect(emptyAreaRatio(page([72]))).toBeCloseTo(1 - 2 / 40); // 72..84 spans two bands
    expect(emptyAreaRatio(page(Array.from({ length: 40 }, (_, i) => i * 20)))).toBe(0);
    expect(nearEmptyPages([page(Array.from({ length: 30 }, (_, i) => i * 20)), page([72, 92])])).toEqual([1]);
  });
});

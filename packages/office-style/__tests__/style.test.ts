import JSZip from "jszip";
import { checkWritingStyle, describeStyle, extractStyle, StyleProfileSchema, textPieces } from "../src";
import { analyzeWriting, headingCase, isPassive, splitSentences, topTerms } from "../src/writing";
import { corporateDocx, darkPptx, harborXlsx } from "./fixtures/templates";

describe("extractStyle: Word", () => {
  it("reads theme, page, styles, lists, table, header and footer", async () => {
    const p = extractStyle(await corporateDocx());
    expect(StyleProfileSchema.parse(p)).toEqual(p);
    expect(p.kind).toBe("docx");
    expect(p.theme?.fonts).toEqual({ major: "Georgia", minor: "Verdana" });
    expect(p.theme?.colors.accent1).toBe("7A1F3D");
    const d = p.document!;
    expect(d.page).toMatchObject({ size: "A4", orientation: "portrait", marginsMm: { top: 20, left: 30 } });
    expect(d.body).toMatchObject({ font: "Verdana", sizePt: 10 });
    // Localised style id, matched by its built-in name.
    expect(d.styles.find((s) => s.role === "heading1")).toMatchObject({ id: "berschrift1", font: "Georgia", sizePt: 18, bold: true, color: "7A1F3D" });
    expect(d.lists.bullet).toMatchObject({ format: "bullet", text: "■", color: "C9A227", style: "ListBullet" });
    expect(d.lists.number).toMatchObject({ format: "decimal", color: "7A1F3D" });
    expect(d.table).toMatchObject({ style: "Northwind Table", headerFill: "7A1F3D", headerBold: true });
    expect(d.header?.text).toBe("Northwind Advisory | Confidential");
    expect(d.footer?.pattern).toBe("Page {page} of {pages}");
    expect(d.numberedHeadings).toBe(true);
  });

  it("profiles the writing", async () => {
    const w = extractStyle(await corporateDocx()).writing;
    expect(w.lang).toBe("en-GB");
    expect(w.englishHeuristics).toBe(true);
    expect(w.sentences).toBeGreaterThanOrEqual(10);
    expect(w.sentenceWords!.median).toBeLessThan(15);
    expect(w.register).toMatchObject({ tone: "formal", i: 0, contractions: 0 });
    expect(w.register!.we).toBeGreaterThan(5);
    expect(w.headings.case).toBe("sentence");
    expect(w.bullets).toMatchObject({ form: "fragment", endPunctuation: "none" });
    expect(w.dateFormats).toContain("D Month YYYY");
    expect(w.numberFormats).toContain("1,234.5");
    expect(w.terms!.map((t) => t.term)).toContain("distribution partner");
  });

  it("is deterministic", async () => {
    const bytes = await corporateDocx();
    expect(JSON.stringify(extractStyle(bytes))).toBe(JSON.stringify(extractStyle(bytes)));
  });
});

describe("extractStyle: PowerPoint", () => {
  it("reads size, dark master, text styles and layouts", async () => {
    const k = extractStyle(await darkPptx()).deck!;
    expect(k.slideSize).toEqual({ widthIn: 10, heightIn: 5.63, aspect: "16:9" });
    // bg1 maps to dk1 on this master: the background is the dark colour and the text is light.
    expect(k).toMatchObject({ background: "0B1F33", backgroundKind: "solid", text: "FFFFFF" });
    expect(k.title).toMatchObject({ font: "Georgia", sizePt: 30, bold: true, color: "FFFFFF" });
    expect(k.layouts.map((l) => [l.name, l.type])).toEqual([
      ["Midnight Title", "title"],
      ["Midnight Content", "obj"],
      ["Midnight Section", "secHead"],
      ["Midnight Two Content", "twoObj"],
      ["Midnight Blank", "blank"],
    ]);
    // A layout placeholder without its own box inherits the master's.
    const content = k.layouts[1]!;
    expect(content.placeholders.find((p) => p.type === "title")!.box).toEqual({ x: 0.6, y: 0.35, w: 8.8, h: 0.85 });
    expect(content.placeholders.find((p) => p.type === "obj")).toMatchObject({ idx: 1 });
  });
});

describe("extractStyle: Excel", () => {
  it("reads default font, header row, formats, widths and styles", async () => {
    const b = extractStyle(await harborXlsx()).workbook!;
    expect(b.defaultFont).toEqual({ name: "Verdana", sizePt: 9, color: "1B1B1B" });
    expect(b.headerRow).toEqual({ bold: true, italic: false, fontColor: "FFFFFF", fill: "2E5E4E", border: "bottom medium" });
    expect(b.numberFormats).toEqual(['#,##0.00 "EUR"', "dd.mm.yyyy"]);
    expect(b.columnWidths).toEqual({ min: 12, median: 16, max: 22, count: 3 });
    expect(b.cellStyles).toEqual(["Harbor Header"]);
    expect(b.tableStyles).toEqual(["TableStyleMedium7"]);
  });
});

describe("extractStyle: bad input", () => {
  it("refuses non-Office bytes and a zip without an Office part", async () => {
    expect(() => extractStyle(new TextEncoder().encode("hello"))).toThrow(/Not a .docx/);
    const zip = new JSZip();
    zip.file("a.txt", "x");
    const bytes = await zip.generateAsync({ type: "uint8array" });
    expect(() => extractStyle(bytes)).toThrow(/not a .docx/);
  });
});

describe("writing heuristics", () => {
  it("splits sentences without breaking on abbreviations", () => {
    expect(splitSentences("We met Dr. Smith on Monday. It went well, e.g. on price. Next steps follow.")).toEqual([
      "We met Dr. Smith on Monday.",
      "It went well, e.g. on price.",
      "Next steps follow.",
    ]);
  });
  it("finds passive voice", () => {
    expect(isPassive("The report was written by the team.")).toBe(true);
    expect(isPassive("The figures are shown in the appendix.")).toBe(true);
    expect(isPassive("The team wrote the report.")).toBe(false);
  });
  it("tells heading cases apart", () => {
    expect(headingCase("Market size by country")).toBe("sentence");
    expect(headingCase("Market Size by Country")).toBe("title");
    expect(headingCase("MARKET SIZE BY COUNTRY")).toBe("upper");
    expect(headingCase("Results")).toBeNull();
  });
  it("keeps names, numbers and e-mail addresses out of terms", () => {
    const terms = topTerms(
      ["Write to ana@example.com about the price list.", "We met Contoso about the price list in 2026.", "Contoso likes the price list. Contoso pays 100."],
      new Set(["contoso"]),
    ).map((t) => t.term);
    expect(terms).toContain("price list");
    expect(terms.join(" ")).not.toMatch(/contoso|example|2026|100/);
  });
  it("reports only generic metrics for other languages", () => {
    const w = analyzeWriting({
      headings: ["Ergebnisse des Quartals"],
      paragraphs: [
        "Wir haben im dritten Quartal mehr Umsatz erzielt als geplant. Die Kosten sind stabil geblieben und die Marge ist gestiegen. Das Team hat zwei neue Kunden gewonnen und die Lieferzeiten verkürzt. Für das nächste Jahr planen wir den Ausbau des Vertriebs.",
      ],
      bullets: [],
      declaredLangs: ["de-DE"],
    });
    expect(w.lang).toBe("de-DE");
    expect(w.detectedLang).toBe("de");
    expect(w.englishHeuristics).toBe(false);
    expect(w.passiveShare).toBeNull();
    expect(w.register).toBeNull();
    expect(w.terms).toBeNull();
    expect(w.sentences).toBe(4);
  });
});

describe("describeStyle", () => {
  it("gives at most 25 plain lines with look and writing rules", async () => {
    for (const bytes of [await corporateDocx(), await darkPptx(), await harborXlsx()]) {
      const lines = describeStyle(extractStyle(bytes));
      expect(lines.length).toBeLessThanOrEqual(25);
      expect(lines.join("\n")).not.toMatch(/—/);
    }
    const word = describeStyle(extractStyle(await corporateDocx())).join("\n");
    expect(word).toMatch(/Heading 1: Georgia, 18 pt, bold, #7A1F3D/);
    expect(word).toMatch(/sentence case/);
    expect(word).toMatch(/do not type numbers in heading text/);
    expect(word).toMatch(/short fragments/);
    expect(describeStyle(extractStyle(await corporateDocx()), { maxLines: 5 })).toHaveLength(5);
  });
});

describe("checkWritingStyle", () => {
  it("flags drift from the profile, rule by rule", async () => {
    const profile = extractStyle(await corporateDocx());
    profile.writing.avoid.push("synergy");
    const findings = checkWritingStyle(
      [
        { path: "blocks[0]", role: "heading", text: "Our Plan For The Next Quarter" },
        { path: "blocks[1]", role: "paragraph", text: "I think we'll grow, and the long list of reasons that we have collected over many months of careful work with partners and customers in every region shows that the growth is real and lasting." },
        { path: "blocks[2]", role: "bullet", text: "We will hire two people for the logistics team next month." },
        { path: "blocks[3]", role: "bullet", text: "Synergy with partners" },
        { path: "blocks[4]", role: "paragraph", text: "You can read the details in the appendix." },
        { path: "blocks[5]", role: "paragraph", text: "You should approve the plan." },
      ],
      profile,
    );
    const rules = (path: string) => findings.filter((f) => f.path === path).map((f) => f.rule);
    expect(rules("blocks[0]")).toEqual(["Y2"]);
    expect(rules("blocks[1]")).toEqual(expect.arrayContaining(["Y1", "Y6"]));
    expect(rules("blocks[2]")).toEqual(["Y4"]);
    expect(rules("blocks[3]")).toEqual(["Y8"]);
    expect(findings.some((f) => f.rule === "Y6" && /addresses the reader|never addresses/.test(f.message))).toBe(true);
    expect(findings.every((f) => f.severity === "warning")).toBe(true);
  });

  it("passes text written in the profile's style", async () => {
    const profile = extractStyle(await corporateDocx());
    const text = ["# Next steps", "We will present the shortlist in May. The board should approve the budget first.", "- Approve the budget", "- Confirm the shortlist"].join("\n");
    expect(textPieces(text).map((p) => p.role)).toEqual(["heading", "paragraph", "bullet", "bullet"]);
    expect(checkWritingStyle(text, profile)).toEqual([]);
  });
});

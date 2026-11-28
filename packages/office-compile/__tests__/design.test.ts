import {
  type DeckSpecInput,
  type DocumentSpecInput,
  formatMoney,
  moneyColumns,
  parseDeckSpec,
  parseDocumentSpec,
  parseWorkbookSpec,
  totalsRow,
  type WorkbookSpecInput,
} from "@vatsonai/office-spec";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { compileDeck, compileDocument, compileWorkbook } from "../src";
import { cardLayout, statusColor } from "../src/pptx/cards";
import { cellCurrency, withCurrency } from "../src/xlsx/money";

// The design pass (2026-11-22): the default look, after our blind A/B
// review. Totals, currency in money cells, header bands, notes,
// structured slides (cards, decision), the document title block.

async function part(bytes: Uint8Array, name: string): Promise<string> {
  return (await (await JSZip.loadAsync(bytes)).file(name)?.async("string")) ?? "";
}
async function workbook(input: WorkbookSpecInput) {
  const p = parseWorkbookSpec(input);
  if (!p.ok) throw new Error(JSON.stringify(p.issues));
  return compileWorkbook(p.spec);
}
async function deck(input: DeckSpecInput) {
  const p = parseDeckSpec(input);
  if (!p.ok) throw new Error(JSON.stringify(p.issues));
  return compileDeck(p.spec);
}
async function document(input: DocumentSpecInput) {
  const p = parseDocumentSpec(input);
  if (!p.ok) throw new Error(JSON.stringify(p.issues));
  return (await compileDocument(p.spec)).bytes;
}

/** Style index of a cell, then its number format code, font colour and fill. */
function cellLook(sheet: string, styles: string, ref: string) {
  const s = Number(new RegExp(`<c r="${ref}"[^>]*?\\bs="(\\d+)"`).exec(sheet)?.[1] ?? 0);
  const xfs = [.../<cellXfs[^>]*>([\s\S]*?)<\/cellXfs>/.exec(styles)![1].matchAll(/<xf\b[^>]*?(?:\/>|>[\s\S]*?<\/xf>)/g)].map((m) => m[0]);
  const xf = xfs[s]!;
  const numFmtId = Number(/numFmtId="(\d+)"/.exec(xf)?.[1] ?? 0);
  const fmts = new Map([...styles.matchAll(/<numFmt numFmtId="(\d+)" formatCode="([^"]*)"/g)].map((m) => [Number(m[1]), m[2].replace(/&quot;/g, '"')]));
  const fonts = [.../<fonts[^>]*>([\s\S]*?)<\/fonts>/.exec(styles)![1].matchAll(/<font>[\s\S]*?<\/font>|<font\/>/g)].map((m) => m[0]);
  const fills = [.../<fills[^>]*>([\s\S]*?)<\/fills>/.exec(styles)![1].matchAll(/<fill>[\s\S]*?<\/fill>/g)].map((m) => m[0]);
  const font = fonts[Number(/fontId="(\d+)"/.exec(xf)?.[1] ?? 0)] ?? "";
  return {
    numFmt: fmts.get(numFmtId),
    font: /<color rgb="FF([0-9A-F]{6})"/.exec(font)?.[1],
    bold: /<b\/>/.test(font),
    fill: /<fgColor rgb="FF([0-9A-F]{6})"/.exec(fills[Number(/fillId="(\d+)"/.exec(xf)?.[1] ?? 0)] ?? "")?.[1],
  };
}

describe("totals and money for slide and page tables", () => {
  it("sums figure columns, names a placeholder total, and skips text", () => {
    expect(totalsRow(["Line", "Budget", "Owner"], [["Rent", 1200, "Ann"], ["Pay", 800.5, "Bo"]], "Total")).toEqual(["Total", 2000.5, null]);
    expect(totalsRow(["Month", "Bike sales"], [["July", "[[Bike sales July]]"], ["August", "[[Bike sales August]]"]], "Q3 total")).toEqual(["Q3 total", "[[Q3 total Bike sales]]"]);
    expect(totalsRow(["Name", "Role"], [["Ann", "Chair"], ["Bo", "Minutes"]], "Total")).toBeNull();
  });

  it("totals only what adds up: the amount, never unit prices, rates or the quantity of a price list", () => {
    const quote = [
      ["On-site support (days)", 3, 650, 1950],
      ["Laptop setup", 12, 45, 540],
      ["Network check", 1, 900, 900],
    ];
    expect(totalsRow(["Item", "Quantity", "Unit price", "Amount"], quote, "Total")).toEqual(["Total", null, null, 3390]);
    // No unit-price header: the quantity x price = amount relation still marks the factors.
    expect(totalsRow(["Item", "Days", "EUR", "Line EUR"], quote, "Total")).toEqual(["Total", null, null, 3390]);
    expect(totalsRow(["Role", "Hourly rate", "Hours"], [["Dev", 80, 10], ["QA", 60, 5]], "Total")).toEqual(["Total", null, 15]);
    expect(totalsRow(["Tétel", "Egységár (Ft)", "Összeg (Ft)"], [["a", 100, 300], ["b", 50, 100]], "Összesen")).toEqual(["Összesen", null, 400]);
  });

  it("warns when a typed totals row adds up a unit-price column", () => {
    const found = (r: { ok: boolean; issues?: { severity: string; message: string }[]; warnings?: { severity: string; message: string }[] }) => (r.ok ? r.warnings : r.issues) ?? [];
    const issues = found(parseDocumentSpec({
      title: "Quote",
      blocks: [{ kind: "table", columns: ["Item", "Quantity", "Unit price", "Amount"], rows: [["Support", 3, 650, 1950], ["Laptops", 12, 45, 540], ["Total", 15, 695, 2490]] }],
    }));
    expect(issues.some((i) => i.severity === "warning" && /"Unit price"/.test(i.message) && /quantity x unit price/.test(i.message))).toBe(true);
    const deck = found(parseDeckSpec({
      title: "Quote",
      slides: [
        { kind: "title", title: "Quote" },
        { kind: "table", title: "Prices", columns: ["Item", "Qty", "Price each", "Amount"], rows: [["A", 2, 10, 20], ["B", 1, 5, 5], ["Total", 3, 15, 25]] },
        { kind: "closing", title: "Next" },
      ],
    }));
    expect(deck.some((i) => i.severity === "warning" && /Price each/.test(i.message))).toBe(true);
  });

  it("formats money in the language's way and finds money columns", () => {
    expect(formatMoney(1200, "EUR", "en-US")).toBe("€1,200");
    expect(formatMoney(1200, "EUR", "de-DE")).toBe("1.200 €");
    expect(formatMoney(1200, "kr", "en-US")).toBe("1,200 kr");
    expect(moneyColumns(["Item", "Budget (EUR)", "Share %", "Cost"], [["a", 1, 2, 3]], undefined)).toEqual([undefined, "EUR", undefined, undefined]);
    expect(moneyColumns(["Item", "Cost", "Headcount"], [["a", 1, 2]], "USD")).toEqual([undefined, "USD", undefined]);
  });

  it("deck table: a computed total row, currency in the cells and a note line", async () => {
    const { bytes, issues } = await deck({
      title: "Q3",
      slides: [{ kind: "table", title: "Costs by line", columns: ["Line", "Budget", "Actual"], rows: [["Rent", 1200, 1300], ["Pay", 800, 750]], total: true, currency: "EUR", note: "Main message: costs ran 50 EUR over plan." }],
    });
    expect(issues).toEqual([]);
    const xml = await part(bytes, "ppt/slides/slide1.xml");
    for (const t of ["Total", "€2,000", "€2,050", "€1,200", "Main message: costs ran 50 EUR over plan."]) expect(xml).toContain(`<a:t>${t}</a:t>`);
  });

  it("document table: total row bold on the tint, money cells, and the title block closes with a rule", async () => {
    const xml = await part(
      await document({ title: "Budget", lang: "de-DE", blocks: [{ kind: "table", columns: ["Posten", "Betrag (EUR)"], rows: [["Miete", 1200], ["Löhne", 800]], total: true }] }),
      "word/document.xml",
    );
    expect(xml).toContain("Summe");
    expect(xml).toContain("2.000 €");
    expect(xml).toMatch(/<w:shd [^>]*w:fill="EEF2F7"/);
    expect(xml).toMatch(/<w:pStyle w:val="Title"\/>[\s\S]*?<w:bottom w:val="single"[^>]*w:color="1F3A5F"/);
  });
});

describe("structured slides", () => {
  it("cards: side by side when short, a list of bands when long or many", () => {
    const short = [{ title: "Renewal risk", fields: [{ label: "Impact", value: "High" }] }, { title: "Hiring", fields: [{ label: "Impact", value: "Medium" }] }];
    expect(cardLayout(short, { w: 12.1, h: 5.2 })).toBe("row");
    const many = Array.from({ length: 5 }, (_, i) => ({ title: `Step ${i + 1}` }));
    expect(cardLayout(many, { w: 12.1, h: 5.2 })).toBe("list");
    expect(statusColor("On track")).toBe("15803D");
    expect(statusColor("Late by 2 weeks")).toBe("B91C1C");
  });

  it("cards and decision slides compile without warnings and carry their labels", async () => {
    const { bytes, issues } = await deck({
      title: "Board",
      slides: [
        { kind: "title", title: "Board update" },
        {
          kind: "cards",
          title: "Main risks",
          cards: [
            { title: "[[Risk 1]]", fields: [{ label: "Impact", value: "[[Impact 1]]" }, { label: "Mitigation", value: "[[Mitigation 1]]" }], tone: "negative" },
            { title: "[[Risk 2]]", fields: [{ label: "Impact", value: "[[Impact 2]]" }, { label: "Mitigation", value: "[[Mitigation 2]]" }] },
            { title: "[[Risk 3]]", fields: [{ label: "Status", value: "On track" }] },
          ],
        },
        { kind: "decision", title: "Decision for the board", ask: "Approve a sales office in Warsaw", fields: [{ label: "Cost", value: "[[Cost of the office]]" }, { label: "Opening", value: "[[Planned opening date]]" }, { label: "Recommendation", value: "Approve" }] },
      ],
    });
    expect(issues).toEqual([]);
    const cards = await part(bytes, "ppt/slides/slide2.xml");
    expect(cards).toContain("<a:t>Impact: </a:t>");
    // a:pPr is only valid as the first child of a paragraph: a labelled field is one paragraph with one a:pPr.
    expect(cards).not.toMatch(/<\/a:r><a:pPr\b/);
    expect(cards).toContain("<a:t>−</a:t>");
    expect(cards).toContain("<a:t>2</a:t>");
    const decision = await part(bytes, "ppt/slides/slide3.xml");
    for (const t of ["Approve a sales office in Warsaw", "Cost", "Opening", "Recommendation"]) expect(decision).toContain(`<a:t>${t}</a:t>`);
  });

  it("a two-column slide with tones puts + and - markers before the headings", async () => {
    const { bytes } = await deck({
      title: "Q3",
      slides: [{ kind: "twoColumn", title: "What worked and what did not", left: { heading: "What worked", tone: "positive", bullets: ["[[Worked 1]]", "[[Worked 2]]"] }, right: { heading: "What did not", tone: "negative", bullets: ["[[Did not 1]]", "[[Did not 2]]"] } }],
    });
    const xml = await part(bytes, "ppt/slides/slide1.xml");
    expect(xml).toContain("<a:t>+</a:t>");
    expect(xml).toContain('<a:srgbClr val="15803D"/>');
    expect(xml).toContain('<a:srgbClr val="B91C1C"/>');
  });
});

describe("workbook design defaults", () => {
  it("puts the currency a label names into the money cells, never into shares or counts", async () => {
    const bytes = await workbook({
      locale: "en-US",
      sheets: [
        {
          name: "Plan",
          cells: [
            { ref: "A1", value: "Opening cash (EUR)", role: "label" },
            { ref: "B1", value: 35000, role: "input", style: { numFmt: "#,##0" } },
            { ref: "A2", value: "Monthly growth", role: "label" },
            { ref: "B2", value: 0.02, role: "input", style: { numFmt: "0.0%" } },
            { ref: "A3", value: "Headcount (EUR budget)", role: "label" },
            { ref: "B3", value: 12, role: "input", style: { numFmt: "#,##0" } },
            { ref: "A5", value: "EUR" },
            { ref: "B5", value: "Jul", role: "header" },
            { ref: "C5", value: "Aug", role: "header" },
            { ref: "A6", value: "Revenue", role: "label" },
            { ref: "B6", value: 22000, style: { numFmt: "#,##0" } },
            { ref: "C6", formula: "B6*1.02", style: { numFmt: "#,##0" } },
          ],
        },
      ],
    });
    const sheet = await part(bytes, "xl/worksheets/sheet1.xml");
    const styles = await part(bytes, "xl/styles.xml");
    expect(cellLook(sheet, styles, "B1").numFmt).toContain('"€"#,##0');
    expect(cellLook(sheet, styles, "B2").numFmt).toBe("0.0%");
    expect(cellLook(sheet, styles, "B3").numFmt).not.toContain("€");
    // The corner cell "EUR" of the month header row labels the figures under it, and joins the band.
    expect(cellLook(sheet, styles, "C6").numFmt).toContain('"€"#,##0');
    expect(cellLook(sheet, styles, "A5")).toMatchObject({ fill: "1F3A5F", font: "FFFFFF", bold: true });
    expect(withCurrency("#,##0.00", "HUF", "hu-HU")).toBe('#,##0.00 "Ft"');
    expect(withCurrency(undefined, "CHF", "en-GB")).toBe('#,##0 "CHF"');
  });

  it("a table totals row sums the amount column, never the unit price", async () => {
    const bytes = await workbook({
      locale: "en-GB",
      sheets: [
        {
          name: "Quote",
          tables: [
            {
              at: "A1",
              totalsRow: true,
              columns: [{ header: "Item" }, { header: "Quantity" }, { header: "Unit price (EUR)", numFmt: "#,##0" }, { header: "Amount (EUR)", numFmt: "#,##0" }],
              rows: [["Support", 3, 650, 1950], ["Laptops", 12, 45, 540]],
            },
          ],
        },
      ],
    });
    const sheet = await part(bytes, "xl/worksheets/sheet1.xml");
    expect(sheet).toContain("[Amount (EUR)])");
    expect(sheet).not.toContain("[Unit price (EUR)])");
  });

  it("warns when a table total sums a unit-price column", () => {
    const r = parseWorkbookSpec({
      sheets: [{ name: "Q", tables: [{ at: "A1", totalsRow: true, columns: [{ header: "Item" }, { header: "Unit price (EUR)", total: "sum" }], rows: [["a", 1], ["b", 2]] }] }],
    });
    const found = r.ok ? r.warnings : r.issues;
    expect(found.some((i) => i.severity === "warning" && /Unit price/.test(i.message))).toBe(true);
  });

  it("bands a pale header row, leaves a lone section header unfilled, and writes notes under the sheet", async () => {
    const bytes = await workbook({
      locale: "en-GB",
      sheets: [
        {
          name: "Costs",
          cells: [
            { ref: "A1", value: "Inputs", role: "header" },
            { ref: "A3", value: "Cost line", role: "header", style: { fill: "DCE6F1" } },
            { ref: "B3", value: "Budget (GBP)", role: "header", style: { fill: "DCE6F1" } },
            { ref: "A4", value: "Rent", role: "label" },
            { ref: "B4", value: 1200, role: "input" },
          ],
          notes: ["Variance = actual - budget.", "Red [[...]] cells are missing facts."],
          charts: [{ type: "column", anchor: "A6", categories: "A4:A4", series: [{ name: "Budget", values: "B4:B4" }] }],
        },
      ],
    });
    const sheet = await part(bytes, "xl/worksheets/sheet1.xml");
    const styles = await part(bytes, "xl/styles.xml");
    expect(cellLook(sheet, styles, "A3")).toMatchObject({ fill: "1F3A5F", font: "FFFFFF" });
    expect(cellLook(sheet, styles, "A1").fill).toBeUndefined();
    expect(cellLook(sheet, styles, "B4").numFmt).toContain('"£"#,##0');
    const strings = await part(bytes, "xl/sharedStrings.xml");
    expect(strings).toContain("Variance = actual - budget.");
    // Notes in rows 6-7 (one free row under row 4); the chart anchored at A6 moves under them.
    expect(sheet).toMatch(/<c r="A6"[^>]*t="s"/);
    expect(sheet).toMatch(/<c r="A7"[^>]*t="s"/);
    const drawing = await part(bytes, "xl/drawings/drawing1.xml");
    expect(/<xdr:from><xdr:col>0<\/xdr:col><xdr:colOff>0<\/xdr:colOff><xdr:row>(\d+)<\/xdr:row>/.exec(drawing)?.[1]).toBe("8");
  });

  it("a table's header is the dark band and its totals row sums the money columns by default", async () => {
    const bytes = await workbook({
      locale: "en-US",
      sheets: [
        {
          name: "Invoices",
          tables: [{ at: "A1", columns: [{ header: "Client" }, { header: "Amount (USD)", numFmt: "#,##0.00" }, { header: "Days late" }], rows: [["A", 100, 3], ["B", 250.5, 10]], totalsRow: true }],
        },
      ],
    });
    const sheet = await part(bytes, "xl/worksheets/sheet1.xml");
    const styles = await part(bytes, "xl/styles.xml");
    expect(cellLook(sheet, styles, "B1")).toMatchObject({ fill: "1F3A5F", font: "FFFFFF", bold: true });
    expect(cellLook(sheet, styles, "B2").numFmt).toContain('"$"#,##0.00');
    expect(sheet).toMatch(/<c r="B4"[^>]*><f>SUBTOTAL\(109,/);
    expect(sheet).not.toMatch(/<c r="C4"[^>]*><f>/);
  });

  it("finds the currency from the row label before the column header", () => {
    const cells = new Map([
      ["A2", { ref: "A2", value: "Rent (GBP)" }],
      ["B1", { ref: "B1", value: "Budget (EUR)", role: "header" as const }],
      ["B2", { ref: "B2", value: 1 }],
    ]);
    expect(cellCurrency(cells, 1, 1)).toBe("GBP");
  });
});

describe("stat figures with a word unit", () => {
  it("leaves slack so a figure such as '18 months' stays on one line", async () => {
    const out = await deck({ title: "Runway", slides: [{ kind: "stat", title: "Customers and runway", stats: [{ value: "12", caption: "Enterprise customers" }, { value: "18 months", caption: "Cash runway" }] }] });
    const xml = await part(out.bytes, "ppt/slides/slide1.xml");
    const before = xml.slice(0, xml.indexOf("<a:t>18 months</a:t>"));
    const size = Number([...before.matchAll(/sz="(\d+)"/g)].at(-1)?.[1]) / 100;
    expect(size).toBeLessThanOrEqual(66);
  });
});

import { findOfficeTools, nearEmptyPages, pdfWords, renderToPngs } from "@vatsonai/office-render";
import {
  countPlaceholders,
  type DeckSpecInput,
  layoutWorkbookSpec,
  type DocumentSpecInput,
  parseDeckSpec,
  parseDocumentSpec,
  parseWorkbookSpec,
  SHEET_TITLE_STYLE,
  splitPlaceholders,
  type WorkbookSpecInput,
} from "@vatsonai/office-spec";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { compileDeck, compileDocument, compileWorkbook } from "../src";
import { accountingFormat } from "../src/xlsx/number-formats";
import { planPrintLayout } from "../src/xlsx/print";
import { emptyChartFindings, reviewWorkbookSpec } from "../src";
import { keepListItems, pageNumberPattern, withoutTitleHeading } from "../src/docx/compile";
import { boardUpdate, budgetVsActual, cashFlowPlan, expensePolicy, printShopCashPlan, softwareBoardUpdate, studioBudgetActual } from "./benchmark-specs";

// Engine gaps our blind A/B review showed (2026-11-22),
// each reproduced from the spec our agent sent for that brief.

const tools = findOfficeTools();
export const withLibreOffice = it.skipIf(!tools);

async function part(bytes: Uint8Array, name: string): Promise<string> {
  return (await (await JSZip.loadAsync(bytes)).file(name)?.async("string")) ?? "";
}

async function workbook(input: WorkbookSpecInput): Promise<Uint8Array> {
  const parsed = parseWorkbookSpec(input);
  if (!parsed.ok) throw new Error(JSON.stringify(parsed.issues));
  return compileWorkbook(parsed.spec);
}

async function deck(input: DeckSpecInput): Promise<Uint8Array> {
  const parsed = parseDeckSpec(input);
  if (!parsed.ok) throw new Error(JSON.stringify(parsed.issues));
  return (await compileDeck(parsed.spec)).bytes;
}

async function document(input: DocumentSpecInput): Promise<Uint8Array> {
  const parsed = parseDocumentSpec(input);
  if (!parsed.ok) throw new Error(JSON.stringify(parsed.issues));
  return (await compileDocument(parsed.spec)).bytes;
}

/** Style index (`s`) of a cell in a sheet part, and the cell's inline or shared text. */
function cellStyle(sheetXml: string, ref: string): number {
  const m = new RegExp(`<c r="${ref}"[^>]*?\\bs="(\\d+)"`).exec(sheetXml);
  return m ? Number(m[1]) : 0;
}

/** Font colour and fill colour of a cellXfs entry. */
function xfColours(stylesXml: string, index: number): { font?: string; fill?: string } {
  const xfs = [.../<cellXfs[^>]*>([\s\S]*?)<\/cellXfs>/.exec(stylesXml)![1].matchAll(/<xf\b[^>]*?(?:\/>|>[\s\S]*?<\/xf>)/g)].map((m) => m[0]);
  const xf = xfs[index]!;
  const fontId = Number(/fontId="(\d+)"/.exec(xf)?.[1] ?? 0);
  const fillId = Number(/fillId="(\d+)"/.exec(xf)?.[1] ?? 0);
  const fonts = [.../<fonts[^>]*>([\s\S]*?)<\/fonts>/.exec(stylesXml)![1].matchAll(/<font>[\s\S]*?<\/font>|<font\/>/g)].map((m) => m[0]);
  const fills = [.../<fills[^>]*>([\s\S]*?)<\/fills>/.exec(stylesXml)![1].matchAll(/<fill>[\s\S]*?<\/fill>/g)].map((m) => m[0]);
  return {
    font: /<color rgb="FF([0-9A-F]{6})"/.exec(fonts[fontId] ?? "")?.[1],
    fill: /<fgColor rgb="FF([0-9A-F]{6})"/.exec(fills[fillId] ?? "")?.[1],
  };
}

export const placeholderWorkbook: WorkbookSpecInput = {
  locale: "en-US",
  title: "Operating costs vs budget",
  sheets: [
    {
      name: "Summary",
      title: false,
      cells: [
        { ref: "A1", value: "Cost line", role: "header" },
        { ref: "B1", value: "Budget", role: "header" },
        { ref: "A2", value: "[[Cost line 1]]", role: "label" },
        { ref: "B2", value: 0, role: "input", placeholder: true, style: { numFmt: "#,##0" } },
        { ref: "A3", value: "Rent", role: "label" },
        { ref: "B3", value: 1200, role: "input", style: { numFmt: "#,##0" } },
      ],
      tables: [{ at: "D1", columns: [{ header: "Owner" }, { header: "Due" }], rows: [["[[Name]]", "Friday"]] }],
    },
  ],
};

export const placeholderDeck: DeckSpecInput = {
  title: "Board update",
  slides: [
    { kind: "title", title: "Board update [[Month]]" },
    { kind: "bullets", title: "Results", bullets: ["Revenue of [[amount]] against a plan of [[plan]]", "Plant 2 on schedule"] },
    { kind: "table", title: "Plan", columns: ["Item", "Value"], rows: [["Capex", "[[EUR m]]"]] },
  ],
};

export const placeholderDocument: DocumentSpecInput = {
  title: "Expense policy",
  lang: "en-GB",
  blocks: [
    { kind: "paragraph", text: "Claims above [[limit]] need approval from the finance lead." },
    { kind: "paragraph", text: ["Owner: ", { text: "finance lead name", placeholder: true }] },
    { kind: "table", columns: ["Category", "Limit"], rows: [["Meals", "[[amount]]"]] },
  ],
};

describe("placeholders", () => {
  it("splits [[x]] marks and counts them in any spec, flags included", () => {
    expect(splitPlaceholders("Revenue of [[amount]] in [[month]].")).toEqual([
      { text: "Revenue of ", placeholder: false },
      { text: "[[amount]]", placeholder: true },
      { text: " in ", placeholder: false },
      { text: "[[month]]", placeholder: true },
      { text: ".", placeholder: false },
    ]);
    expect(splitPlaceholders("No marks [here].")).toEqual([{ text: "No marks [here].", placeholder: false }]);
    expect(countPlaceholders(placeholderWorkbook)).toBe(3);
    expect(countPlaceholders(placeholderDeck)).toBe(4);
    expect(countPlaceholders(placeholderDocument)).toBe(3);
  });

  it("workbook: a placeholder cell shows [[x]] in bold dark red with no fill of its own, and a comment", async () => {
    const bytes = await workbook(placeholderWorkbook);
    const sheet = await part(bytes, "xl/worksheets/sheet1.xml");
    const styles = await part(bytes, "xl/styles.xml");
    const strings = await part(bytes, "xl/sharedStrings.xml");
    expect(strings).toContain("<t>[[Cost line 1]]</t>");
    expect(strings).toContain("<t>[[Name]]</t>");
    for (const ref of ["A2", "B2", "D2"]) expect(xfColours(styles, cellStyle(sheet, ref)).font).toBe("A4161A");
    expect(styles).not.toContain("FDEDED");
    // A plain input keeps its own look.
    expect(xfColours(styles, cellStyle(sheet, "B3"))).toEqual({ font: "0000FF", fill: "FFF2CC" });
    const comments = await part(bytes, "xl/comments1.xml");
    expect(comments.match(/Placeholder: replace with the real value\./g)).toHaveLength(3);
  });

  it("deck: every [[x]] is a bold run, dark red on light slides and light coral on the dark cover, never boxed", async () => {
    const bytes = await deck(placeholderDeck);
    const xml = [1, 2, 3].map((n) => part(bytes, `ppt/slides/slide${n}.xml`));
    const [cover, bullets, table] = await Promise.all(xml);
    const marked = (s: string, colour: string) =>
      [...s.matchAll(/<a:r><a:rPr\b([^>]*)>((?:(?!<\/a:rPr>)[\s\S])*)<\/a:rPr><a:t>([^<]*)<\/a:t><\/a:r>/g)]
        .filter((m) => / b="1"/.test(m[1]) && m[2].includes(`<a:srgbClr val="${colour}"/>`))
        .map((m) => m[3]);
    expect(marked(cover, "FFB4A9")).toEqual(["[[Month]]"]);
    expect(marked(bullets, "A4161A")).toEqual(["[[amount]]", "[[plan]]"]);
    expect(marked(table, "A4161A")).toEqual(["[[EUR m]]"]);
    for (const s of [cover, bullets, table]) expect(s).not.toContain("<a:highlight>");
    // The text around a placeholder stays in its own, unmarked run.
    expect(bullets).toMatch(/<a:t>Revenue of <\/a:t>/);
  });

  it("document: [[x]] and placeholder runs become bold dark red [[x]] runs without shading", async () => {
    const xml = await part(await document(placeholderDocument), "word/document.xml");
    const marked = [...xml.matchAll(/<w:r>(?:(?!<\/w:r>)[\s\S])*?<w:color w:val="A4161A"\/>(?:(?!<\/w:r>)[\s\S])*?<w:t[^>]*>([^<]*)<\/w:t><\/w:r>/g)].map((m) => m[1]);
    expect(marked).toEqual(["[[limit]]", "[[finance lead name]]", "[[amount]]"]);
    expect(xml).not.toContain("FDEDED");
  });
});

/** Every custom number format code a workbook's styles declare. */
async function numFmts(bytes: Uint8Array): Promise<string[]> {
  const xml = await part(bytes, "xl/styles.xml");
  return [...xml.matchAll(/<numFmt numFmtId="\d+" formatCode="([^"]*)"/g)].map((m) => m[1]!.replaceAll("&quot;", '"'));
}

describe("workbook number formats", () => {
  it("writes money and amounts in the accounting style, locale aware, and leaves other formats alone", () => {
    expect(accountingFormat("$#,##0", "en-US")).toBe('$#,##0_);($#,##0);"-"_)');
    expect(accountingFormat("#,##0", "en-GB")).toBe('#,##0_);(#,##0);"-"_)');
    expect(accountingFormat('#,##0 "EUR"', "de-DE")).toBe('#,##0 "EUR";-#,##0 "EUR";"-"');
    // A currency format without separators gets them.
    expect(accountingFormat('0.00 "€"', "de-DE")).toBe('#,##0.00 "€";-#,##0.00 "€";"-"');
    for (const kept of ["0.0%", "mm/dd/yyyy", "#,##0;[Red]-#,##0", "@", "0", "0.00E+00", "General"]) expect(accountingFormat(kept, "en-US")).toBe(kept);
  });

  it("compiles the cash plan's money cells in accounting style and one percent precision per sheet", async () => {
    const spec: WorkbookSpecInput = {
      locale: "en-US",
      sheets: [
        {
          name: "Plan",
          cells: [
            { ref: "A1", value: -1200, role: "input", style: { numFmt: "$#,##0" } },
            { ref: "A2", value: 0, role: "input", style: { numFmt: "#,##0" } },
            { ref: "B1", value: 0.04, role: "input", style: { numFmt: "0.0%" } },
            { ref: "B2", value: 0.1, role: "input", style: { numFmt: "0%" } },
            { ref: "C1", value: 46000, style: { numFmt: "mm/dd/yyyy" } },
          ],
        },
      ],
    };
    const formats = await numFmts(await workbook(spec));
    expect(formats).toEqual(expect.arrayContaining(['$#,##0_);($#,##0);"-"_)', '#,##0_);(#,##0);"-"_)', "0.0%", "mm/dd/yyyy"]));
    expect(formats).not.toContain("$#,##0");
    expect(formats).not.toContain("0%");
    const plain = await numFmts(await workbook({ ...spec, accounting: false }));
    expect(plain).toContain("$#,##0");
  });
});

describe("workbook layout", () => {
  const parsed = (input: WorkbookSpecInput) => {
    const r = parseWorkbookSpec(input);
    if (!r.ok) throw new Error(JSON.stringify(r.issues));
    return r.spec;
  };
  const at = (spec: ReturnType<typeof layoutWorkbookSpec>, ref: string) => spec.sheets[0].cells.find((c) => c.ref === ref);

  it("cash plan: the month header moves down onto its table, months get the year, a title row comes first", () => {
    const out = layoutWorkbookSpec(parsed(cashFlowPlan));
    // Row 1 held the month header ten rows above the figures (row 11); it now sits in row 10.
    expect(at(out, "B1")).toBeUndefined();
    expect(at(out, "B10")).toMatchObject({ value: "Jan 2027", role: "header" });
    expect(at(out, "G10")?.value).toBe("Jun 2027");
    expect(at(out, "H10")?.value).toBe("Total");
    expect(at(out, "A10")?.value).toBe("Cash flow");
    // The chart's categories follow the header.
    expect(out.sheets[0].charts?.[0].categories).toBe("'Cash Plan'!B10:G10");
    // The workbook title is the sheet's title row.
    expect(at(out, "A1")).toMatchObject({ value: "Bike Shop Cash Plan Jan–Jun 2027", style: SHEET_TITLE_STYLE });
    // Idempotent: a laid-out spec stays as it is.
    expect(layoutWorkbookSpec(out)).toEqual(out);
  });

  it("print shop plan: the one-page Assumptions sheet folds into the top of the plan, every reference follows", () => {
    const out = layoutWorkbookSpec(parsed(printShopCashPlan));
    // Assumptions printed alone on a near-empty page 2; it is now the plan's input block.
    expect(out.sheets.map((s) => s.name)).toEqual(["Cash plan"]);
    const plan = out.sheets[0];
    const cell = (ref: string) => plan.cells.find((c) => c.ref === ref);
    expect(cell("A1")?.value).toBe("Print shop cash plan Jul–Dec 2027");
    expect(cell("A3")?.value).toBe("Assumptions");
    expect(cell("B4")).toMatchObject({ value: 35000, role: "input" });
    // The month header closes its one-row gap and sits on the figures.
    expect(cell("B13")?.value).toBe("Jul 2027");
    expect(cell("B14")?.formula).toBe("B4");
    expect(cell("C15")?.formula).toBe("B15*(1+B7)");
    expect(cell("B19")?.formula).toBe("SUM(B15:B18)");
    expect(plan.charts?.[0]).toMatchObject({ anchor: "A22", categories: "'Cash plan'!B13:G13", series: [{ values: "'Cash plan'!B20:G20" }] });
    expect(plan.freeze).toEqual({ rows: 13, cols: 1 });
  });

  it("budget vs actual: the threshold under the totals moves above the table; name, formats and chart follow", () => {
    const out = layoutWorkbookSpec(parsed(studioBudgetActual));
    const sheet = out.sheets[0];
    const cell = (ref: string) => sheet.cells.find((c) => c.ref === ref);
    expect(cell("A1")?.value).toBe("Design studio – Budget vs actual, October 2027");
    expect(cell("A2")?.value).toBe("Flag threshold");
    expect(cell("B2")).toMatchObject({ value: 0.1, role: "input" });
    expect(cell("A4")?.value).toBe("Category");
    expect(cell("F5")?.formula).toBe('IF(E5>Threshold,"OVER","")');
    expect(cell("B10")?.formula).toBe("SUM(B5:B8)");
    expect(out.names).toEqual([expect.objectContaining({ name: "Threshold", ref: "'Budget vs actual'!$B$2" })]);
    expect(sheet.conditionalFormats?.map((c) => c.range)).toEqual(["F5:F8", "F10", "D5:D8", "D5:D8"]);
    expect(sheet.charts?.[0]).toMatchObject({ categories: "'Budget vs actual'!A5:A8" });
    expect(sheet.freeze).toEqual({ rows: 4, cols: 0 });
  });

  it("gives input cells a fill by default and names empty input cells", async () => {
    const sheet = await part(await workbook({ sheets: [{ name: "S", cells: [{ ref: "A1", value: 5, role: "input" }] }] }), "xl/worksheets/sheet1.xml");
    const styles = await part(await workbook({ sheets: [{ name: "S", cells: [{ ref: "A1", value: 5, role: "input" }] }] }), "xl/styles.xml");
    expect(xfColours(styles, cellStyle(sheet, "A1"))).toEqual({ font: "0000FF", fill: "FFF2CC" });
    const findings = reviewWorkbookSpec(parsed(budgetVsActual)).filter((f) => f.rule === "W3");
    expect(findings.map((f) => f.message)).toEqual([expect.stringMatching(/^Input cells B6, C6, B7, C7, B8, C8 and 8 more are empty/)]);
  });

  it("fits a sheet a little taller than a page onto one page; a long sheet still spans pages", () => {
    const rows = (n: number) => ({ name: "S", cells: Array.from({ length: n }, (_, i) => ({ ref: `A${i + 1}`, value: i })) });
    const page = (n: number) => planPrintLayout(parsed({ locale: "en-US", sheets: [rows(n)] }).sheets[0], new Map(), "en-US");
    expect(page(40).fitPage).toBe(false); // fits as it is
    expect(page(55).fitPage).toBe(true); // 1100 px on a 912 px page
    expect(page(120).fitPage).toBe(false);
  });

  it("leaves a sheet alone when a reference cannot be moved safely", () => {
    const spec = parsed({
      title: "Plan 2027",
      sheets: [{ name: "S", cells: [{ ref: "A1", value: "Item", role: "header" }, { ref: "B1", value: 1, role: "input" }, { ref: "B2", formula: "SUM(1:1)" }] }],
    });
    expect(layoutWorkbookSpec(spec)).toEqual(spec);
  });

  it("right-aligns a header over figures that start rows below it", async () => {
    const bytes = await workbook({
      sheets: [{ name: "S", title: false, cells: [{ ref: "B1", value: "Jan", role: "header" }, { ref: "B4", value: 40000, role: "input", style: { numFmt: "#,##0" } }] }],
    });
    const sheet = await part(bytes, "xl/worksheets/sheet1.xml");
    const styles = await part(bytes, "xl/styles.xml");
    const xfs = [.../<cellXfs[^>]*>([\s\S]*?)<\/cellXfs>/.exec(styles)![1].matchAll(/<xf\b[^>]*?(?:\/>|>[\s\S]*?<\/xf>)/g)].map((m) => m[0]);
    expect(xfs[cellStyle(sheet, "B1")]).toContain('horizontal="right"');
  });
});

describe("charts with no data", () => {
  it("workbook: a chart over empty input cells is an error finding (budget vs actual)", () => {
    const r = parseWorkbookSpec(budgetVsActual);
    if (!r.ok) throw new Error("spec");
    const charts = reviewWorkbookSpec(r.spec).filter((f) => f.path.startsWith("sheets[0].charts[0]") && f.severity === "error");
    expect(charts).toEqual([expect.objectContaining({ rule: "W8", message: expect.stringMatching(/^Chart "Budget vs actual by cost line" has no data/) })]);
    // The studio sheet has figures: no finding.
    const ok = parseWorkbookSpec(studioBudgetActual);
    if (!ok.ok) throw new Error("spec");
    expect(reviewWorkbookSpec(ok.spec).filter((f) => f.path.includes("charts") && f.severity === "error")).toEqual([]);
  });

  it("workbook: warns when a chart takes in the totals row", () => {
    const r = parseWorkbookSpec({
      sheets: [
        {
          name: "S",
          cells: [
            { ref: "A1", value: "North" }, { ref: "B1", value: 5 },
            { ref: "A2", value: "South" }, { ref: "B2", value: 7 },
            { ref: "A3", value: "Total", role: "total" }, { ref: "B3", formula: "SUM(B1:B2)", role: "total" },
          ],
          charts: [{ type: "column", title: "Sales", anchor: "D1", categories: "A1:A3", series: [{ values: "B1:B3" }], yAxis: { numFmt: "0" } }],
        },
      ],
    });
    if (!r.ok) throw new Error("spec");
    expect(reviewWorkbookSpec(r.spec).map((f) => f.message)).toContain("Chart includes a totals or header row, so one bar dwarfs the rest; chart the lines only");
  });

  it("workbook: once results are cached, a chart whose formulas all come to 0 is an error", async () => {
    const spec = parseWorkbookSpec({
      title: "Plan",
      sheets: [
        {
          name: "S",
          title: false,
          cells: [
            { ref: "A1", value: "Q1" }, { ref: "B1", value: 0, role: "input" }, { ref: "C1", formula: "B1*2", style: { numFmt: "0" } },
            { ref: "A2", value: "Q2" }, { ref: "B2", value: 0, role: "input" }, { ref: "C2", formula: "B2*2", style: { numFmt: "0" } },
          ],
          charts: [{ type: "column", title: "Doubled", anchor: "E1", categories: "A1:A2", series: [{ values: "C1:C2" }], yAxis: { numFmt: "0" } }],
        },
      ],
    });
    if (!spec.ok) throw new Error("spec");
    // A cached 0 per point, as the recalc writes it.
    const bytes = await workbook(spec.spec);
    const zip = await JSZip.loadAsync(bytes);
    const chart = (await zip.file("xl/charts/chart1.xml")!.async("string")).replace(/<c:numCache>([\s\S]*?)<\/c:numCache>/g, (_m, inner: string) =>
      `<c:numCache>${/<c:formatCode>[\s\S]*?<\/c:formatCode>/.exec(inner)?.[0] ?? ""}<c:ptCount val="2"/><c:pt idx="0"><c:v>0</c:v></c:pt><c:pt idx="1"><c:v>0</c:v></c:pt></c:numCache>`,
    );
    zip.file("xl/charts/chart1.xml", chart);
    const zeros = await zip.generateAsync({ type: "uint8array" });
    expect(await emptyChartFindings(spec.spec, zeros)).toEqual([expect.objectContaining({ path: "sheets[0].charts[0]", severity: "error" })]);
    const filled = chart.replace(/<c:pt idx="1"><c:v>0<\/c:v>/g, '<c:pt idx="1"><c:v>4</c:v>');
    zip.file("xl/charts/chart1.xml", filled);
    expect(await emptyChartFindings(spec.spec, await zip.generateAsync({ type: "uint8array" }))).toEqual([]);
  });

  it("workbook: a chart over placeholder inputs waits for data (a note under the sheet), not an error", async () => {
    const input = {
      title: "KPI dashboard",
      sheets: [
        {
          name: "S",
          title: false,
          cells: [
            { ref: "A1", value: "July" }, { ref: "B1", value: "[[Revenue, July]]", role: "input" }, { ref: "C1", formula: 'IF(ISNUMBER(B1),B1,"")', style: { numFmt: "0" } },
            { ref: "A2", value: "August" }, { ref: "B2", value: "[[Revenue, August]]", role: "input" }, { ref: "C2", formula: 'IF(ISNUMBER(B2),B2,"")', style: { numFmt: "0" } },
            { ref: "A3", value: "Target" }, { ref: "B3" , role: "input" },
          ],
          charts: [
            { type: "column", title: "Revenue by month", anchor: "E1", categories: "A1:A2", series: [{ values: "C1:C2" }], yAxis: { numFmt: "0" } },
            { type: "column", title: "Target", anchor: "E20", categories: "A3:A3", series: [{ values: "B3:B3" }], yAxis: { numFmt: "0" } },
          ],
        },
      ],
    } as WorkbookSpecInput;
    const spec = parseWorkbookSpec(input);
    if (!spec.ok) throw new Error("spec");
    expect(reviewWorkbookSpec(spec.spec).filter((f) => f.severity === "error")).toEqual([]);
    const bytes = await workbook(spec.spec);
    expect(await emptyChartFindings(spec.spec, bytes)).toEqual([]);
    const strings = await (await JSZip.loadAsync(bytes)).file("xl/sharedStrings.xml")!.async("string");
    expect(strings).toContain("[[Revenue by month: the chart fills in once the inputs are entered]]");
  });

  it("deck: a chart of only empty or zero values is rejected; an empty extra series is a warning", () => {
    const zero = parseDeckSpec({ title: "T", slides: [{ kind: "chart", title: "Sales", chart: { type: "column", categories: ["Q1", "Q2"], series: [{ name: "Sales", values: [0, null] }] } }] });
    expect(zero.ok).toBe(false);
    expect(zero.ok ? [] : zero.issues.map((i) => i.message)).toContain("Chart has no data: every value is empty or zero. Give it the figures, or use another slide kind");
    const extra = parseDeckSpec({ title: "T", slides: [{ kind: "chart", title: "Sales", chart: { type: "column", categories: ["Q1", "Q2"], series: [{ name: "Sales", values: [3, 4] }, { name: "Plan", values: [null, null] }] } }] });
    expect(extra.ok && extra.warnings.map((w) => w.message)).toContain('Series "Plan" has no values; drop it or fill it');
  });
});

describe("document pagination", () => {
  it("keeps a short list whole and a long list's last two items together", () => {
    expect(keepListItems(3)).toEqual([true, true, false]);
    expect(keepListItems(8)).toEqual([true, false, false, false, false, false, true, false]);
  });

  it("expense policy: lead-in paragraphs keep with their table or list, widow control is on", async () => {
    const bytes = await document(expensePolicy);
    const xml = await part(bytes, "word/document.xml");
    const para = (text: string) => [...xml.matchAll(/<w:p>[\s\S]*?<\/w:p>/g)].map((m) => m[0]).find((p) => p.includes(text))!;
    expect(para("The table below shows the maximum amount")).toContain("<w:keepNext/>");
    expect(para("The following costs are personal")).toContain("<w:keepNext/>");
    // The bullet list has 8 items: the 7th keeps with the 8th, so the last never stands alone.
    expect(para("Upgrades to business or first class")).toContain("<w:keepNext/>");
    expect(para("Gifts to colleagues")).not.toContain("<w:keepNext/>");
    expect(await part(bytes, "word/styles.xml")).toMatch(/<w:pPrDefault><w:pPr><w:widowControl\/>/);
  });

  withLibreOffice("expense policy renders on 2 pages (was 3, the last holding one bullet)", async () => {
    const { pdf } = await renderToPngs(await document(expensePolicy), "docx", { tools: tools!, dpi: 20 });
    const pages = await pdfWords(pdf, tools!);
    expect(pages).toHaveLength(2);
    expect(nearEmptyPages(pages)).toEqual([]);
    // The spending-limits heading, its lead-in and the table share a page.
    const page = pages.findIndex((p) => p.words.some((w) => w.text === "Spending"));
    expect(pages[page].words.some((w) => w.text === "Home-office")).toBe(true);
    expect(pages[page].words.some((w) => w.text === "below")).toBe(true);
  }, 120_000);
});

describe("document title and footer", () => {
  it("drops a first heading that repeats the title (expense policy)", async () => {
    const xml = await part(await document(expensePolicy), "word/document.xml");
    expect(xml.match(/>Expense policy</g)).toHaveLength(1);
    // A first heading with other text stays.
    expect(withoutTitleHeading({ title: "Policy", blocks: [{ kind: "heading", level: 1, text: "Scope" }, { kind: "paragraph", text: "x" }] })).toHaveLength(2);
  });

  it("adds a page-number footer by default, in the document language, beside the footer text; none turns it off", async () => {
    const footerXml = async (input: Record<string, unknown>) => {
      const r = parseDocumentSpec({ title: "T", blocks: [{ kind: "paragraph", text: "x" }], ...input });
      if (!r.ok) throw new Error("spec");
      const zip = await JSZip.loadAsync((await compileDocument(r.spec)).bytes);
      const name = Object.keys(zip.files).find((f) => /^word\/footer\d*\.xml$/.test(f));
      return name ? zip.file(name)!.async("string") : null;
    };
    const en = (await footerXml({}))!;
    expect(en).toMatch(/>Page <\/w:t>[\s\S]*PAGE[\s\S]*> of <\/w:t>[\s\S]*NUMPAGES/);
    const hu = (await footerXml({ lang: "hu-HU", footer: "Bizalmas" }))!;
    expect(hu).toContain(">Bizalmas<");
    expect(hu).toContain("<w:tab/>");
    expect(hu).toContain(">. oldal / <");
    expect(await footerXml({ pageNumbers: "page" })).not.toContain("NUMPAGES");
    expect(await footerXml({ pageNumbers: "none" })).toBeNull();
    expect(pageNumberPattern("xx-YY", "pageOfTotal")).toBe("{p} / {n}");
  });
});

describe("deck section dividers and the short table", () => {
  const warnings = (input: DeckSpecInput) => {
    const r = parseDeckSpec(input);
    if (!r.ok) throw new Error("spec");
    return r.warnings.map((w) => `${w.path}: ${w.message}`);
  };

  it("board update: 4 dividers for 6 content slides is a finding; the software update has none", () => {
    expect(warnings(boardUpdate)).toContain(
      "slides: 4 section slides for 6 content slides: a divider before every slide or two is an empty page. Drop the section slides (the titles carry the story), or keep them only for parts of 2+ slides",
    );
    expect(warnings(softwareBoardUpdate).filter((w) => w.includes("section"))).toEqual([]);
    // A divider with nothing after it.
    expect(warnings({ title: "T", slides: [{ kind: "bullets", title: "A", bullets: ["x"] }, { kind: "section", title: "Next" }, { kind: "closing", title: "End" }] })).toContain(
      'slides[1]: Section "Next" has no slides after it; drop the divider',
    );
  });

  it("board update: the 7-row cost table grows its rows and sits in the middle of the body", async () => {
    const xml = await part(await deck(boardUpdate), "ppt/slides/slide5.xml");
    const y = Number(/<p:graphicFrame>[\s\S]*?<a:off x="\d+" y="(\d+)"/.exec(xml)![1]);
    const rows = [...xml.matchAll(/<a:tr h="(\d+)"/g)].map((m) => Number(m[1]));
    const tableH = rows.reduce((a, b) => a + b, 0);
    // Rows 1.35x their measured 0.4 in.
    expect(rows[1]).toBeGreaterThan(0.5 * 914_400);
    // Body from 1.55 in to 6.75 in (the 16:9 layout): equal gaps above and below.
    const gapAbove = y - 1.55 * 914_400;
    const gapBelow = 6.75 * 914_400 - (y + tableH);
    expect(gapAbove).toBeGreaterThan(0.5 * 914_400);
    expect(Math.abs(gapAbove - gapBelow)).toBeLessThan(0.02 * 914_400);
  });
});

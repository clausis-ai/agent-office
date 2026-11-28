import { findOfficeTools, recalcWorkbook, renderToPngs, validatePackage, workbookLayoutScan } from "@vatsonai/office-render";
import { HU_WORKBOOK_SPEC } from "../../../test-fixtures/hu-workbook";
import { EXAMPLE_WORKBOOK_SPEC, parseWorkbookSpec, type WorkbookSpecInput } from "@vatsonai/office-spec";
import JSZip from "jszip";
import { execFileSync } from "node:child_process";
import { mkdtempSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { describe, expect, it } from "vitest";
import { buildWorkbook, compileWorkbook, totalLabel } from "../src";
import { localizeChart, zeroBaseValueAxis } from "../src/xlsx/post-pass";
import { planPrintLayout } from "../src/xlsx/print";
import { estimateColumnWidths } from "../src/xlsx/widths";

const tools = findOfficeTools();
const withLibreOffice = it.skipIf(!tools);

async function parts(bytes: Uint8Array) {
  const zip = await JSZip.loadAsync(bytes);
  const read = async (p: string) => (await zip.file(p)?.async("string")) ?? "";
  return { names: Object.keys(zip.files), read };
}

/** Cell `<c>` element for a ref in a worksheet part. */
function cell(xml: string, ref: string): string {
  return new RegExp(`<c r="${ref}"[^>]*?(?:/>|>[\\s\\S]*?</c>)`).exec(xml)?.[0] ?? "";
}

const cachedValue = (xml: string, ref: string) => /<v>([^<]*)<\/v>/.exec(cell(xml, ref))?.[1];

function parseOrThrow(input: WorkbookSpecInput) {
  const parsed = parseWorkbookSpec(input);
  if (!parsed.ok) throw new Error(JSON.stringify(parsed.issues));
  return parsed.spec;
}

async function compile(input: WorkbookSpecInput) {
  const parsed = parseWorkbookSpec(input);
  if (!parsed.ok) throw new Error(JSON.stringify(parsed.issues));
  return compileWorkbook(parsed.spec);
}

describe("golden: EXAMPLE_WORKBOOK_SPEC (en-US)", () => {
  it("compiles a valid package with IronCalc cached values and US letter paper", async () => {
    const r = await buildWorkbook(EXAMPLE_WORKBOOK_SPEC, { recalc: "never" });
    expect(r.ok, r.ok ? "" : r.feedback).toBe(true);
    if (!r.ok) return;
    expect(r.package.issues).toEqual([]);
    expect(r.cachedValuesBy).toBe("ironcalc");
    const { read } = await parts(r.bytes);
    const plan = await read("xl/worksheets/sheet2.xml");
    // 300 units * $125; cost = revenue * 0.42 + $18,000.
    expect(cachedValue(plan, "C2")).toBe("37500");
    expect(cachedValue(plan, "D2")).toBe("33750");
    expect(plan).toMatch(/<pageSetup [^>]*paperSize="1"/);
    expect(await read("xl/workbook.xml")).toContain('<sheet name="Assumptions"');
  }, 60_000);
});

describe("golden: Hungarian locale workbook", () => {
  withLibreOffice("compiles, recalculates with zero errors and keeps real cached values", async () => {
    const r = await buildWorkbook(HU_WORKBOOK_SPEC);
    expect(r.ok, r.feedback).toBe(true);
    if (!r.ok) return;
    expect(r.recalculated).toBe(true);
    expect(r.formulaCount).toBe(23);
    expect(r.package.issues).toEqual([]);

    const { read } = await parts(r.bytes);
    const terv = await read("xl/worksheets/sheet2.xml");
    // 300 db * 12 500 Ft; cost = revenue * 0.42 + 1 800 000.
    expect(cachedValue(terv, "C2")).toBe("3750000");
    expect(cachedValue(terv, "D2")).toBe("3375000");
    expect(cachedValue(terv, "G2")).toBe("828125");
    // Totals row: table-qualified structured refs, so LibreOffice evaluates them too.
    expect(cell(terv, "C8")).toContain("<f>SUBTOTAL(109,HaviTerv[Árbevétel])</f>");
    expect(cachedValue(terv, "C8")).toBe("27187500");
    expect(cachedValue(terv, "B8")).toBe("2175");
  }, 60_000);

  it("writes every spec feature into the package", async () => {
    const bytes = await compile(HU_WORKBOOK_SPEC);
    const { names, read } = await parts(bytes);
    expect((await validatePackage(bytes, "xlsx")).issues).toEqual([]);

    const wb = await read("xl/workbook.xml");
    expect(wb).toContain('<sheet name="Feltevések"');
    expect(wb).toContain('<sheet name="Terv"');
    expect(wb).toMatch(/<definedName name="Egysegar">'Feltevések'!\$B\$3<\/definedName>/);
    expect(wb).toMatch(/fullCalcOnLoad="1"/);

    const feltevesek = await read("xl/worksheets/sheet1.xml");
    expect(feltevesek).toContain('<sheetPr><tabColor rgb="FF1F4E79"/><pageSetUpPr fitToPage="1"/></sheetPr>');
    expect(feltevesek).toMatch(/<dataValidation type="decimal"[^>]*operator="between"[^>]*sqref="B4"><formula1>0<\/formula1><formula2>1<\/formula2>/);
    // The assumption note is a real cell comment.
    expect(names.some((n) => /^xl\/comments\d+\.xml$/.test(n))).toBe(true);

    const terv = await read("xl/worksheets/sheet2.xml");
    expect(terv).toMatch(/<pane xSplit="1" ySplit="1"/);
    expect(terv).toMatch(/<conditionalFormatting sqref="E2:E7"><cfRule type="cellIs" dxfId="(\d+)" priority="1" operator="lessThan"><formula>0<\/formula>/);
    // Schema order: conditionalFormatting before pageMargins.
    expect(terv.indexOf("<conditionalFormatting")).toBeLessThan(terv.indexOf("<pageMargins"));

    const dxfId = Number(/cfRule type="cellIs" dxfId="(\d+)"/.exec(terv)![1]);
    const styles = await read("xl/styles.xml");
    const dxfs = /<dxfs count="(\d+)">([\s\S]*?)<\/dxfs>/.exec(styles)!;
    const dxfList = dxfs[2].match(/<dxf>[\s\S]*?<\/dxf>/g)!;
    expect(Number(dxfs[1])).toBe(dxfList.length);
    expect(dxfList[dxfId]).toContain('<color rgb="FFC00000"/>');

    const table = await read("xl/tables/table1.xml");
    expect(table).toContain('displayName="HaviTerv"');
    expect(table).toContain('ref="A1:E8"');
    expect(table).toContain('totalsRowLabel="Összesen"');

    const chart = await read("xl/charts/chart1.xml");
    expect(chart).toContain("<c:barChart>");
    expect(chart).toContain("Terv!$C$2:$C$7");
    expect(chart).toMatch(/<c:valAx>[\s\S]*formatCode="#,##0 &quot;Ft&quot;"/);
    expect(chart).toContain('<a:srgbClr val="1F4E79"/>');
    expect(chart).toContain('<c:legendPos val="b"/>');
  });

  it("puts the spec font on every cell format (no silent Calibri)", async () => {
    const bytes = await compile(HU_WORKBOOK_SPEC);
    const styles = await (await parts(bytes)).read("xl/styles.xml");
    const fonts = /<fonts[^>]*>([\s\S]*?)<\/fonts>/.exec(styles)![1].match(/<font>[\s\S]*?<\/font>/g)!;
    const cellXfs = /<cellXfs[^>]*>([\s\S]*?)<\/cellXfs>/.exec(styles)![1];
    const fontIds = [...cellXfs.matchAll(/fontId="(\d+)"/g)].map((m) => Number(m[1]));
    expect(fontIds.length).toBeGreaterThan(3);
    for (const id of fontIds) expect(fonts[id]).toContain('<name val="Arial"/>');
  });

  withLibreOffice("renders in hu-HU: sheet pages plus the chart page", async () => {
    const r = await buildWorkbook(HU_WORKBOOK_SPEC);
    if (!r.ok) throw new Error(r.feedback);
    const out = await renderToPngs(r.bytes, "xlsx", { locale: "hu-HU", dpi: 40, tools: tools! });
    expect(out.pages.length).toBeGreaterThanOrEqual(2);
  }, 60_000);
});

/** Font and number format a cell's style resolves to (`s` -> cellXfs -> fonts/numFmts). */
async function cellLook(bytes: Uint8Array, sheet: string, ref: string) {
  const { read } = await parts(bytes);
  const styles = await read("xl/styles.xml");
  const xfs = /<cellXfs[^>]*>([\s\S]*?)<\/cellXfs>/.exec(styles)![1].match(/<xf [^>]*?(?:\/>|>[\s\S]*?<\/xf>)/g)!;
  const fonts = /<fonts[^>]*>([\s\S]*?)<\/fonts>/.exec(styles)![1].match(/<font>[\s\S]*?<\/font>|<font\/>/g)!;
  const c = cell(await read(sheet), ref);
  const xf = xfs[Number(/\ss="(\d+)"/.exec(c)?.[1] ?? 0)];
  const numFmtId = Number(/numFmtId="(\d+)"/.exec(xf)?.[1] ?? 0);
  const numFmt = new RegExp(`<numFmt numFmtId="${numFmtId}" formatCode="([^"]*)"`).exec(styles)?.[1];
  return { cell: c, font: fonts[Number(/fontId="(\d+)"/.exec(xf)?.[1] ?? 0)], numFmt };
}

describe("table totals row", () => {
  const spec: WorkbookSpecInput = {
    sheets: [
      {
        name: "Lista",
        tables: [
          {
            name: "Lista",
            at: "A1",
            totalsRow: true,
            columns: [
              { header: "Tétel" },
              { header: "Érték", role: "input", numFmt: '#,##0 "Ft"', total: "sum" },
              { header: "Darab", role: "link", total: "count" },
              { header: "Megjegyzés", role: "note" },
            ],
            rows: [
              ["Alma", 1_200_000, 3, "x"],
              ["Körte", 800_000, 2, "y"],
            ],
          },
        ],
      },
    ],
  };
  const sheet = "xl/worksheets/sheet1.xml";

  it("is bold and black whatever the column role, and keeps the column's number format", async () => {
    const bytes = await compile(spec);
    for (const ref of ["A4", "B4", "C4", "D4"]) {
      const { font } = await cellLook(bytes, sheet, ref);
      expect(font, ref).toContain("<b/>");
      expect(font, ref).not.toMatch(/rgb="FF(0000FF|008000|595959)"/);
      expect(font, ref).not.toContain("<i/>");
    }
    // Data cells keep their role colour.
    expect((await cellLook(bytes, sheet, "B2")).font).toContain('rgb="FF0000FF"');
    const total = await cellLook(bytes, sheet, "B4");
    // The column's format, in the accounting style (the spec's locale is en-US).
    expect(total.numFmt).toBe("#,##0 &quot;Ft&quot;_);(#,##0 &quot;Ft&quot;);&quot;-&quot;_)");
    // Same totals the engine writes: label, table-qualified SUBTOTALs.
    expect((await cellLook(bytes, sheet, "A4")).cell).toContain('t="s"');
    expect(total.cell).toContain("<f>SUBTOTAL(109,Lista[Érték])</f>");
    expect((await cellLook(bytes, sheet, "C4")).cell).toContain("<f>SUBTOTAL(103,Lista[Darab])</f>");
  });

  it("escapes special characters in the structured column name like the engine", async () => {
    const bytes = await compile({
      sheets: [{ name: "A", tables: [{ name: "T", at: "A1", totalsRow: true, columns: [{ header: "Név" }, { header: "Q[1]#'x", total: "sum" }], rows: [["a", 1]] }] }],
    });
    expect((await cellLook(bytes, sheet, "B3")).cell).toContain("<f>SUBTOTAL(109,T[Q'[1']'#''x])</f>");
  });

  withLibreOffice("LibreOffice reads the totals as bold, black and computed", async () => {
    const r = await buildWorkbook(parseOrThrow(spec));
    if (!r.ok) throw new Error(r.feedback);
    const lo = await recalcWorkbook(r.bytes, { tools: tools! });
    for (const ref of ["A4", "B4", "C4"]) {
      const { font } = await cellLook(lo.bytes, sheet, ref);
      expect(font, ref).toMatch(/<b(?: val="(?:true|1)")?\/>/);
      expect(font, ref).not.toMatch(/rgb="FF(0000FF|008000)"/);
    }
    expect(cachedValue((await (await parts(lo.bytes)).read(sheet)), "B4")).toBe("2000000");
    expect(cachedValue((await (await parts(lo.bytes)).read(sheet)), "C4")).toBe("2");
  }, 60_000);
});

describe("chart language and font", () => {
  const spec = (font?: string): WorkbookSpecInput => ({
    ...HU_WORKBOOK_SPEC,
    font: font ? { name: font } : undefined,
  });

  it("stamps the spec locale on the chart and gives it the workbook font", async () => {
    const { names, read } = await parts(await compile(spec("Liberation Serif")));
    const charts = names.filter((n) => /^xl\/charts\/chart\d+\.xml$/.test(n));
    expect(charts.length).toBeGreaterThan(0);
    for (const name of charts) {
      const xml = await read(name);
      expect(xml).not.toContain("en-US");
      expect(xml).toContain('<c:lang val="hu-HU"/>');
      expect(xml).toMatch(/<a:rPr lang="hu-HU"[^>]*>/);
      // One chart-space txPr, after the chart and before printSettings.
      expect(xml).toMatch(/<\/c:chart>(?:<c:spPr>[\s\S]*?<\/c:spPr>)?<c:txPr>[\s\S]*<a:latin typeface="Liberation Serif"\/>[\s\S]*<\/c:txPr><c:printSettings>/);
    }
  });

  it("without a spec font the chart takes the default font, Calibri", async () => {
    const { read } = await parts(await compile({ ...spec(), locale: "cs-CZ" }));
    const xml = await read("xl/charts/chart1.xml");
    expect(xml).toContain('<c:lang val="cs-CZ"/>');
    expect(xml).not.toContain("en-US");
    expect(xml).toMatch(/<\/c:chart><c:spPr>[\s\S]*?<\/c:spPr><c:txPr>[\s\S]*<a:latin typeface="Calibri"\/>/);
  });

  it("keeps an existing chart-space txPr and escapes the font name", () => {
    const own = '<c:chartSpace><c:lang val="en-US"/><c:chart></c:chart><c:txPr><a:bodyPr/></c:txPr></c:chartSpace>';
    expect(localizeChart(own, "hu-HU", "X")).toBe(own.replace("en-US", "hu-HU"));
    const bare = '<c:chartSpace><c:chart></c:chart><c:spPr><a:noFill/></c:spPr><c:printSettings/></c:chartSpace>';
    const out = localizeChart(bare, "pl-PL", 'A&B "C"');
    expect(out).toMatch(/^<c:chartSpace><c:lang val="pl-PL"\/><c:chart><\/c:chart><c:spPr><a:noFill\/><\/c:spPr><c:txPr>/);
    expect(out).toContain('typeface="A&amp;B &quot;C&quot;"');
  });

  withLibreOffice("LibreOffice draws the chart text in the workbook font, not Calibri", async () => {
    const r = await buildWorkbook(spec("Liberation Serif"));
    if (!r.ok) throw new Error(r.feedback);
    const out = await renderToPngs(r.bytes, "xlsx", { locale: "hu-HU", dpi: 20, tools: tools! });
    const dir = mkdtempSync(join(tmpdir(), "chart-font-"));
    writeFileSync(join(dir, "f.pdf"), out.pdf);
    const fonts = execFileSync(tools!.pdftoppm.replace(/pdftoppm$/, "pdffonts"), [join(dir, "f.pdf")], { encoding: "utf8" });
    expect(fonts).toMatch(/LiberationSerif/);
    expect(fonts).not.toMatch(/Carlito|Calibri/);
  }, 60_000);
});

describe("feedback for the fix round", () => {
  it("rejects a bad spec before compiling, with actionable issues", async () => {
    const r = await buildWorkbook({
      sheets: [{ name: "Lap", cells: [{ ref: "A1", formula: "SZUM(B1:B3)" }] }],
    });
    expect(r.ok).toBe(false);
    if (r.ok) return;
    expect(r.stage).toBe("spec");
    expect(r.feedback).toMatch(/SUM/);
  });

  withLibreOffice("returns formula errors with sheet, ref and formula after recalc", async () => {
    const r = await buildWorkbook({
      sheets: [
        {
          name: "Számítás",
          cells: [
            { ref: "A1", value: 10 },
            { ref: "A2", value: 0 },
            { ref: "B1", formula: "A1/A2" },
            { ref: "B2", formula: "A1*2" },
          ],
        },
      ],
    });
    expect(r.ok).toBe(false);
    if (r.ok || r.stage !== "formulas") throw new Error("expected formula errors");
    expect(r.errors).toEqual([{ sheet: "Számítás", ref: "B1", error: "#DIV/0!", formula: "A1/A2" }]);
    expect(r.feedback).toBe("ERROR 'Számítás'!B1 =A1/A2: evaluates to #DIV/0!");
    // The file is still usable and the good cell carries its value.
    const xml = await (await parts(r.bytes)).read("xl/worksheets/sheet1.xml");
    expect(cachedValue(xml, "B2")).toBe("20");
  }, 60_000);

  it("recalc 'never' still yields a valid file Excel recalculates on open", async () => {
    const r = await buildWorkbook(HU_WORKBOOK_SPEC, { recalc: "never" });
    expect(r.ok).toBe(true);
    if (!r.ok) return;
    expect(r.recalculated).toBe(false);
    expect(r.formulaCount).toBe(23);
    expect(r.package.ok).toBe(true);
  });

  it("recalc 'always' fails loudly without LibreOffice", async () => {
    await expect(buildWorkbook(HU_WORKBOOK_SPEC, { recalc: "always", tools: null })).rejects.toThrow(/LibreOffice/);
  });
});

describe("compiler details", () => {
  it("bar charts put the number format on the value axis", async () => {
    const bytes = await compile({
      sheets: [
        {
          name: "Régiók",
          cells: [
            { ref: "A1", value: "Győr" },
            { ref: "B1", value: 41_000_000 },
            { ref: "A2", value: "Pécs" },
            { ref: "B2", value: 28_500_000 },
          ],
          charts: [
            { type: "bar", anchor: "D1", categories: "A1:A2", series: [{ values: "B1:B2" }], yAxis: { numFmt: '#,##0 "Ft"', title: "Árbevétel" } },
          ],
        },
      ],
    });
    const chart = await (await parts(bytes)).read("xl/charts/chart1.xml");
    expect(chart).toMatch(/<c:valAx>[\s\S]*formatCode="#,##0 &quot;Ft&quot;"[\s\S]*<\/c:valAx>/);
    expect(chart).toMatch(/<c:valAx>[\s\S]*Árbevétel[\s\S]*<\/c:valAx>/);
    // Sheet-local ranges get the chart's own sheet (Excel leaves letter-only names unquoted).
    expect(chart).toContain("<c:f>Régiók!$B$1:$B$2</c:f>");
    // One series: no legend.
    expect(chart).not.toContain("<c:legend>");
    // Top-down like the table: reversed category axis, value axis kept at the bottom.
    expect(chart).toMatch(/<c:catAx>[\s\S]*<c:orientation val="maxMin"\/>[\s\S]*<\/c:catAx>/);
    expect(chart).toMatch(/<c:valAx>[\s\S]*<c:orientation val="minMax"\/>[\s\S]*<c:crosses val="max"\/>[\s\S]*<\/c:valAx>/);
  });

  it("column charts keep the category axis in reading order", async () => {
    const bytes = await compile({
      sheets: [
        {
          name: "Lap",
          cells: [
            { ref: "A1", value: "Q1" },
            { ref: "B1", value: 1 },
            { ref: "A2", value: "Q2" },
            { ref: "B2", value: 2 },
          ],
          charts: [{ type: "column", anchor: "D1", categories: "A1:A2", series: [{ values: "B1:B2" }] }],
        },
      ],
    });
    const chart = await (await parts(bytes)).read("xl/charts/chart1.xml");
    expect(chart).not.toContain("maxMin");
    expect(chart).not.toContain('<c:crosses val="max"/>');
  });

  it("writes list validations, text operands, hidden columns and formula merges", async () => {
    const bytes = await compile({
      sheets: [
        {
          name: "Lista",
          columns: [{ col: "D", hidden: true }],
          merges: ["A10:C10"],
          cells: [
            { ref: "A1", value: "Igen" },
            { ref: "A2", value: "Nem" },
            { ref: "A10", formula: "A1&\" / \"&A2", role: "total" },
            { ref: "D1", value: "rejtett" },
          ],
          validations: [
            { range: "B1:B5", type: "list", values: ["Igen", "Nem", "Talán"], prompt: "Válassz" },
            { range: "C1:C5", type: "list", source: "A1:A2" },
            { range: "E1", type: "whole", min: 1 },
          ],
          conditionalFormats: [
            { range: "B1:B5", rule: { type: "cellIs", operator: "eq", value: "Nem" } },
            { range: "E1:E5", rule: { type: "formula", formula: "=E1>A1" }, style: { bold: true } },
            { range: "F1:F5", rule: { type: "dataBar", color: "0F766E" } },
            { range: "G1:G5", rule: { type: "colorScale", minColor: "F8696B", midColor: "FFEB84", maxColor: "63BE7B" } },
          ],
        },
      ],
    });
    const { read } = await parts(bytes);
    const xml = await read("xl/worksheets/sheet1.xml");
    expect(xml).toContain("<formula1>&quot;Igen,Nem,Talán&quot;</formula1>");
    expect(xml).toContain('prompt="Válassz"');
    expect(xml).toContain("<formula1>$A$1:$A$2</formula1>");
    expect(xml).toMatch(/type="whole"[^>]*operator="greaterThanOrEqual"[^>]*><formula1>1<\/formula1>/);
    expect(xml).toContain('operator="equal"><formula>&quot;Nem&quot;</formula>');
    expect(xml).toContain('<cfRule type="expression" dxfId=');
    expect(xml).toContain("<formula>E1&gt;A1</formula>");
    expect(xml).toContain('<dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF0F766E"/></dataBar>');
    expect(xml).toMatch(/<colorScale><cfvo type="min"\/><cfvo type="percentile" val="50"\/><cfvo type="max"\/>(<color rgb="FF[0-9A-F]{6}"\/>){3}<\/colorScale>/);
    expect(xml.indexOf("<conditionalFormatting")).toBeLessThan(xml.indexOf("<dataValidations"));
    expect(xml).toMatch(/<col min="4" max="4"[^>]*hidden="1"/);
    expect(xml).toContain('<mergeCell ref="A10:C10"/>');
    expect(cell(xml, "A10")).toContain('<f>A1&amp;" / "&amp;A2</f>');
    expect((await validatePackage(bytes, "xlsx")).issues).toEqual([]);
  });

  withLibreOffice("ISO date strings land as real dates that date formulas compute on", async () => {
    const r = await buildWorkbook({
      sheets: [
        {
          name: "Határidők",
          cells: [
            { ref: "E1", value: "2026-11-14", role: "input" },
            { ref: "E2", formula: "E1+30" },
            { ref: "E3", formula: "DATEDIF(A2,E1,\"d\")", style: { numFmt: "#,##0" } },
          ],
          tables: [
            {
              at: "A1",
              columns: [{ header: "Kezdés" }, { header: "Zárás", numFmt: "yyyy.mm.dd." }, { header: "Nap", numFmt: "#,##0" }],
              rows: [
                ["2026-01-05", "2026-11-14", { formula: "B2-A2" }],
                ["2026-02-01", "2026-03-01", { formula: "B3-A3" }],
              ],
            },
          ],
        },
      ],
    });
    expect(r.ok, r.ok ? "" : r.feedback).toBe(true);
    if (!r.ok) return;
    expect(r.cachedValuesBy).toBe("libreoffice");
    const { read } = await parts(r.bytes);
    const xml = await read("xl/worksheets/sheet1.xml");
    // Numbers, not shared strings: no t="s" on the date cells.
    for (const ref of ["E1", "A2", "B2", "A3", "B3"]) expect(cell(xml, ref), ref).not.toMatch(/t="s"/);
    expect(cachedValue(xml, "E1")).toBe("46340");
    expect(cachedValue(xml, "E2")).toBe("46370");
    expect(cachedValue(xml, "C2")).toBe("313");
    expect(cachedValue(xml, "C3")).toBe("28");
    expect(cachedValue(xml, "E3")).toBe("313");
    const styles = await read("xl/styles.xml");
    expect(styles).toContain('formatCode="yyyy.mm.dd."');
  }, 60_000);

  withLibreOffice("LibreOffice opens the post-passed file and recalculates it", async () => {
    const r = await buildWorkbook({
      sheets: [
        {
          name: "Lista",
          cells: [
            { ref: "A1", value: 4 },
            { ref: "A2", formula: "A1*A1" },
          ],
          validations: [{ range: "B1", type: "list", values: ["Igen", "Nem"] }],
          conditionalFormats: [{ range: "A2", rule: { type: "cellIs", operator: "gt", value: 10 } }],
          tabColor: "0F766E",
        },
      ],
    });
    expect(r.ok, r.ok ? "" : r.feedback).toBe(true);
    if (!r.ok) return;
    const xml = await (await parts(r.bytes)).read("xl/worksheets/sheet1.xml");
    expect(cachedValue(xml, "A2")).toBe("16");
  }, 60_000);

  it("estimates widths for unsized columns from headers and formatted numbers", () => {
    const parsed = parseWorkbookSpec({
      sheets: [
        {
          name: "Lap",
          cells: [
            { ref: "A1", value: "Rövid" },
            { ref: "B1", value: 127_725_000, style: { numFmt: '#,##0 "Ft"' } },
            { ref: "C1", formula: "B1*2", style: { numFmt: '#,##0 "Ft"' } },
          ],
          tables: [{ at: "E1", columns: [{ header: "Nagyon hosszú oszlopfejléc" }], rows: [["x"]] }],
        },
      ],
    });
    if (!parsed.ok) throw new Error("spec");
    const w = estimateColumnWidths(parsed.spec.sheets[0], new Map());
    expect(w.get(0)).toBe(8.43);
    // "127 725 000 Ft" is 14 characters.
    expect(w.get(1)).toBeGreaterThanOrEqual(14);
    expect(w.get(2)).toBeGreaterThanOrEqual(13);
    expect(w.get(4)).toBeGreaterThanOrEqual("Nagyon hosszú oszlopfejléc".length + 3);
  });

  describe("print layout", () => {
    const sheetOf = (input: WorkbookSpecInput) => {
      const parsed = parseWorkbookSpec(input);
      if (!parsed.ok) throw new Error(JSON.stringify(parsed.issues));
      return parsed.spec.sheets[0];
    };
    const cols = (n: number, width = 20) => new Map(Array.from({ length: n }, (_, i) => [i, width] as const));
    const row = (n: number) => Array.from({ length: n }, (_, i) => ({ ref: `${String.fromCharCode(65 + i)}1`, value: "x" }));

    it("keeps a sheet that fits portrait A4 portrait, still fit to one page wide", () => {
      const p = planPrintLayout(sheetOf({ sheets: [{ name: "L", cells: row(4) }] }), cols(4), "hu-HU");
      expect(p).toMatchObject({ paper: 9, landscape: false, fitWidth: true });
    });

    it("turns a slightly wide sheet landscape, and fits a wider one to one page across", () => {
      // 6 x 145 px = 870 px: wider than portrait A4 (659), fits landscape (987). Fit to width
      // stays on: the estimate is in the default font and a wider workbook font prints wider.
      expect(planPrintLayout(sheetOf({ sheets: [{ name: "L", cells: row(6) }] }), cols(6), "hu-HU")).toMatchObject({
        landscape: true,
        fitWidth: true,
      });
      // 9 x 145 px = 1305 px: shrink to 76 %.
      expect(planPrintLayout(sheetOf({ sheets: [{ name: "L", cells: row(9) }] }), cols(9), "hu-HU")).toMatchObject({
        landscape: true,
        fitWidth: true,
      });
    });

    it("counts a chart beside the data, skips hidden columns and honours landscape:false", () => {
      const withChart = sheetOf({
        sheets: [
          {
            name: "L",
            cells: [{ ref: "A1", value: "Q1" }, { ref: "B1", value: 1 }],
            charts: [{ type: "column", anchor: "D1", categories: "A1:A1", series: [{ values: "B1:B1" }], widthCols: 8 }],
          },
        ],
      });
      // 3 default columns + an 8-column chart = 704 px > 659.
      expect(planPrintLayout(withChart, new Map(), "hu-HU").landscape).toBe(true);

      const hidden = sheetOf({
        sheets: [{ name: "L", cells: row(6), columns: [{ col: "B", hidden: true }, { col: "C", hidden: true }] }],
      });
      expect(planPrintLayout(hidden, cols(6), "hu-HU").landscape).toBe(false);

      const pinned = sheetOf({ sheets: [{ name: "L", cells: row(6), landscape: false }] });
      expect(planPrintLayout(pinned, cols(6), "hu-HU")).toMatchObject({ landscape: false, fitWidth: true });
    });

    it("lets a very wide sheet span pages instead of shrinking below half size, and uses Letter in the US", () => {
      const wide = sheetOf({ sheets: [{ name: "L", cells: row(20) }] });
      expect(planPrintLayout(wide, cols(20), "hu-HU")).toMatchObject({ landscape: true, fitWidth: false });
      expect(planPrintLayout(sheetOf({ sheets: [{ name: "L", cells: row(2) }] }), cols(2), "en-US").paper).toBe(1);
    });

    it("writes paper, orientation and fit-to-width into the sheet", async () => {
      const bytes = await compile({ locale: "hu-HU", sheets: [{ name: "L", cells: row(9), columns: Array.from({ length: 9 }, (_, i) => ({ col: String.fromCharCode(65 + i), width: 20 })) }] });
      const xml = await (await parts(bytes)).read("xl/worksheets/sheet1.xml");
      expect(xml).toContain('<pageSetUpPr fitToPage="1"/>');
      expect(xml).toMatch(/<pageSetup [^>]*paperSize="9"[^>]*fitToHeight="0"[^>]*orientation="landscape"/);
    });

    it("fits a sheet whose estimate is just under the landscape width (Letter, Arial 11)", async () => {
      // A cash plan: label column 28 + six month columns 16 = 903 px estimated, Letter landscape
      // is 921 px. In Arial 11 it prints wider and the sixth month fell to page 2.
      const months = ["B", "C", "D", "E", "F", "G"];
      const input: WorkbookSpecInput = {
        locale: "en-US",
        font: { name: "Arial", size: 11 },
        sheets: [
          {
            name: "Cash plan",
            columns: [{ col: "A", width: 28 }, ...months.map((col) => ({ col, width: 16 }))],
            cells: [
              { ref: "A1", value: "Closing cash (EUR)" },
              ...months.map((col, i) => ({ ref: `${col}1`, value: 22_000 + i * 2_500.5, style: { numFmt: "#,##0.00" } })),
            ],
          },
        ],
      };
      const sheet = sheetOf(input);
      expect(planPrintLayout(sheet, new Map([[0, 28], ...months.map((_, i) => [i + 1, 16] as const)]), "en-US")).toMatchObject({
        paper: 1,
        landscape: true,
        fitWidth: true,
      });
      const xml = await (await parts(await compile(input))).read("xl/worksheets/sheet1.xml");
      expect(xml).toContain('<pageSetUpPr fitToPage="1"/>');
      expect(xml).toMatch(/<pageSetup [^>]*fitToHeight="0"[^>]*orientation="landscape"/);
      if (!tools) return;
      const pages = await renderToPngs(await compile(input), "xlsx", { tools });
      expect(pages.pages).toHaveLength(1);
    }, 60_000);

    withLibreOffice("a two-page-wide sheet with a chart prints on one landscape page", async () => {
      const cells = Array.from({ length: 6 }, (_, r) => [
        { ref: `A${r + 1}`, value: `Tétel ${r + 1}` },
        { ref: `B${r + 1}`, value: 1_000_000 * (r + 1), style: { numFmt: '#,##0 "Ft"' } },
        { ref: `C${r + 1}`, value: 900_000 * (r + 1), style: { numFmt: '#,##0 "Ft"' } },
        { ref: `D${r + 1}`, value: "Megjegyzés a sorhoz" },
      ]).flat();
      const r = await buildWorkbook({
        sheets: [{ name: "Lap", cells, charts: [{ type: "bar", anchor: "F1", categories: "A1:A6", series: [{ values: "B1:B6" }], widthCols: 8 }] }],
      });
      expect(r.ok, r.ok ? "" : r.feedback).toBe(true);
      if (!r.ok) return;
      const out = await renderToPngs(r.bytes, "xlsx", { locale: "hu-HU", dpi: 30, tools: tools! });
      expect(out.pages.length).toBe(1);
    }, 60_000);
  });

  it("labels totals in the workbook language", () => {
    expect(totalLabel("hu-HU")).toBe("Összesen");
    expect(totalLabel("cs-CZ")).toBe("Celkem");
    expect(totalLabel("en-GB")).toBe("Total");
  });
});

describe("table header layout", () => {
  /** The `<xf>` a cell points at, plus its sheet `<row>` element. */
  async function look(bytes: Uint8Array, sheet: string, ref: string) {
    const { read } = await parts(bytes);
    const styles = await read("xl/styles.xml");
    const xfs = /<cellXfs[^>]*>([\s\S]*?)<\/cellXfs>/.exec(styles)![1].match(/<xf [^>]*?(?:\/>|>[\s\S]*?<\/xf>)/g)!;
    const xml = await read(sheet);
    const xf = xfs[Number(/\ss="(\d+)"/.exec(cell(xml, ref))?.[1] ?? 0)];
    const rowNo = /\d+$/.exec(ref)![0];
    const row = new RegExp(`<row r="${rowNo}"[^>]*>`).exec(xml)?.[0] ?? "";
    const cols = [...xml.matchAll(/<col min="(\d+)" max="(\d+)" width="([\d.]+)"/g)].map((m) => ({ min: Number(m[1]), width: Number(m[3]) }));
    return { xf, row, cols };
  }

  const spec: WorkbookSpecInput = {
    sheets: [
      {
        name: "Lista",
        tables: [
          {
            name: "Lista",
            at: "A1",
            columns: [
              { header: "Kupac", width: 20 },
              { header: "Iznos", numFmt: '#,##0.00 "€"', width: 14 },
              { header: "Rok plaćanja (dana)", numFmt: "0", width: 12 },
              { header: "Razred", width: 12 },
              { header: "Napomena", numFmt: "@", width: 12 },
            ],
            rows: [["Jadran d.o.o.", 4850, 30, "61-90 dana", "x"]],
          },
        ],
        cells: [
          { ref: "H1", value: "Razred", role: "header" },
          { ref: "I1", value: "Iznos", role: "header" },
          { ref: "J1", value: "Udio", role: "header", style: { align: "center" } },
          { ref: "H2", value: "1-30 dana", role: "label" },
          { ref: "I2", formula: "B2", role: "calc", style: { numFmt: '#,##0.00 "€"' } },
          { ref: "J2", value: 0.5, style: { numFmt: "0.0%" } },
        ],
      },
    ],
  };
  const sheet = "xl/worksheets/sheet1.xml";

  it("right-aligns figure headers, indents a text column after a figure, keeps text headers left", async () => {
    const bytes = await compile(spec);
    const iznos = (await look(bytes, sheet, "B1")).xf;
    expect(iznos).toMatch(/horizontal="right"/);
    expect(iznos).toMatch(/indent="2"/);
    expect((await look(bytes, sheet, "A1")).xf).not.toMatch(/horizontal=/);
    // "61-90 dana" right of the day count: indented in header, data and nothing else.
    expect((await look(bytes, sheet, "D1")).xf).toMatch(/indent="1"/);
    expect((await look(bytes, sheet, "D2")).xf).toMatch(/indent="1"/);
    expect((await look(bytes, sheet, "D2")).xf).not.toMatch(/horizontal="right"/);
    expect((await look(bytes, sheet, "A2")).xf).not.toMatch(/indent=/);
    // A text-format column is not a figure column.
    expect((await look(bytes, sheet, "E1")).xf).not.toMatch(/horizontal="right"/);
  });

  it("wraps a header wider than its spec width, with a taller header row, never clipping a word", async () => {
    const bytes = await compile(spec);
    const { xf, row, cols } = await look(bytes, sheet, "C1");
    expect(xf).toMatch(/wrapText="1"/);
    expect(row).toMatch(/customHeight="1"/);
    expect(Number(/ht="([\d.]+)"/.exec(row)?.[1])).toBeGreaterThan(30);
    // Wrap, not widen to one line: 12 grows only to 13, where bold "plaćanja" + filter button + indent fit
    // (stored widths carry Excel's ~0.71 padding).
    expect(cols.find((c) => c.min === 3)?.width).toBeCloseTo(13.7, 0);
    // The whole header row wraps bottom-aligned; a table whose headers all fit stays one plain line.
    const short = await compile({
      sheets: [{ name: "A", tables: [{ at: "A1", columns: [{ header: "Kupac", width: 20 }, { header: "Iznos", numFmt: "0", width: 14 }], rows: [["a", 1]] }] }],
    });
    for (const ref of ["A1", "B1"]) expect((await look(short, sheet, ref)).xf).not.toMatch(/wrapText/);
    expect((await look(short, sheet, "A1")).row).not.toMatch(/customHeight/);
  });

  it("widens a column narrower than its longest header word", async () => {
    const bytes = await compile({
      sheets: [{ name: "A", tables: [{ at: "A1", columns: [{ header: "Kölcségvetés-módosítás", width: 6 }], rows: [["x"]] }] }],
    });
    const { cols } = await look(bytes, sheet, "A1");
    expect(cols.find((c) => c.min === 1)!.width).toBeGreaterThanOrEqual("Kölcségvetés-módosítás".length * 1.1 + 2);
  });

  it("right-aligns a plain header cell over a figure, unless the spec aligns it", async () => {
    const bytes = await compile(spec);
    expect((await look(bytes, sheet, "I1")).xf).toMatch(/horizontal="right"/);
    expect((await look(bytes, sheet, "H1")).xf).not.toMatch(/horizontal=/);
    expect((await look(bytes, sheet, "J1")).xf).toMatch(/horizontal="center"/);
  });
});

describe("table column width is a floor", () => {
  const longName = "Gdańskie Przedsiębiorstwo Budowlane S.A.";
  const spec: WorkbookSpecInput = {
    locale: "pl-PL",
    sheets: [
      {
        name: "Rejestr",
        columns: [{ col: "B", width: 6 }],
        tables: [
          {
            at: "A1",
            columns: [
              { header: "Kontrahent", width: 34 },
              { header: "NIP", width: 12 },
              { header: "Netto", numFmt: '#,##0.00 "zł"', width: 6 },
              { header: "Brutto", numFmt: '#,##0.00 "zł"', width: 12 },
              { header: "Uwagi", width: 30 },
            ],
            rows: [
              ["Piekarnia Kowalski s.c.", "7792345611", 2150, { formula: "C2*1.23" }, "x"],
              [longName, "5842109876", 64_900, { formula: "C3*1.23" }, "y"],
            ],
          },
        ],
      },
    ],
  };
  const widthOf = (xml: string, col: number) => Number(new RegExp(`<col min="${col}" max="${col}" width="([\\d.]+)"`).exec(xml)?.[1]);

  it("raises a spec width (table or sheet column) to the longest literal cell, never shrinks one, ignores formulas", async () => {
    const { read } = await parts(await compile(spec));
    const xml = await read("xl/worksheets/sheet1.xml");
    // 40 characters in a width-34 column: raised so the name is not cut by the NIP beside it.
    expect(widthOf(xml, 1)).toBeGreaterThan(longName.length + 2);
    // Sheet-level width 6 over the 10-digit NIP column is raised too.
    expect(widthOf(xml, 2)).toBeGreaterThan(10);
    // "64 900,00 zł" (12 chars) in a width-6 money column.
    expect(widthOf(xml, 3)).toBeGreaterThan(12);
    // A formula column keeps its spec width (result unknown before recalc), a roomy text column is not shrunk.
    expect(widthOf(xml, 4)).toBeCloseTo(12.7, 0);
    expect(widthOf(xml, 5)).toBeCloseTo(30.7, 0);
  });

  withLibreOffice("prints every word of the table in LibreOffice (no text cut at a filled neighbour, no ###)", async () => {
    const bytes = await compile(spec);
    const out = await renderToPngs(bytes, "xlsx", { tools: tools!, locale: "pl-PL", dpi: 30 });
    const scan = await workbookLayoutScan(bytes, out.pdf, tools!);
    expect(scan.clipped).toEqual([]);
    expect(scan.hashes).toBe(0);
  });
});

describe("bar, column and area value axis starts at 0", () => {
  const sheet = (type: "column" | "bar" | "area" | "line", values: (number | { formula: string })[]): WorkbookSpecInput => ({
    locale: "en-US",
    sheets: [
      {
        name: "Data",
        cells: [
          { ref: "A1", value: "Q3 last year" },
          { ref: "A2", value: "Q3 this year" },
          { ref: "C1", value: 1 },
          ...values.map((v, i) => (typeof v === "number" ? { ref: `B${i + 1}`, value: v } : { ref: `B${i + 1}`, formula: v.formula })),
        ],
        charts: [{ type, anchor: "D1", categories: "Data!$A$1:$A$2", series: [{ name: "Revenue", values: "Data!$B$1:$B$2" }] }],
      },
    ],
  });
  const valAx = async (bytes: Uint8Array) => /<c:valAx>[\s\S]*?<\/c:valAx>/.exec(await (await parts(bytes)).read("xl/charts/chart1.xml"))?.[0] ?? "";

  it("writes <c:min val=\"0\"/> for close positive values on bars, columns and areas", async () => {
    for (const type of ["column", "bar", "area"] as const) {
      expect(await valAx(await compile(sheet(type, [375_000, 420_000]))), type).toMatch(/<c:scaling>[\s\S]*<c:min val="0"\/><\/c:scaling>/);
    }
  });

  it("keeps the auto scale for negative data and for line charts", async () => {
    expect(await valAx(await compile(sheet("column", [-20, 35])))).not.toContain("<c:min ");
    expect(await valAx(await compile(sheet("line", [375_000, 420_000])))).not.toContain("<c:min ");
  });

  it("adds the 0 baseline once formula results are known, and not while they are unknown", async () => {
    const input = sheet("column", [375_000, { formula: "=B1+45000" }]);
    expect(await valAx(await compile(input))).not.toContain("<c:min ");
    const built = await buildWorkbook(input, { recalc: "never" });
    expect(built.ok).toBe(true);
    if (built.ok) expect(await valAx(built.bytes)).toContain('<c:min val="0"/>');
    const negative = await buildWorkbook(sheet("column", [10, { formula: "=B1-45000" }]), { recalc: "never" });
    if (negative.ok) expect(await valAx(negative.bytes)).not.toContain("<c:min ");
  }, 60_000);

  it("is a no-op when a minimum is already set", () => {
    const xml = '<c:barChart><c:ser><c:val><c:numRef><c:numCache><c:ptCount val="1"/><c:pt idx="0"><c:v>5</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser></c:barChart><c:valAx><c:scaling><c:orientation val="minMax"/><c:min val="2"/></c:scaling></c:valAx>';
    expect(zeroBaseValueAxis(xml)).toBe(xml);
  });
});

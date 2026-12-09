import { findOfficeTools } from "@vatsonai/office-render";
import { countPlaceholders, parseWorkbookSpec, type WorkbookSpecInput } from "@vatsonai/office-spec";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { buildWorkbook, compileWorkbook } from "../src";
import { expandThisRow } from "../src/xlsx/post-pass";

const withLibreOffice = it.skipIf(!findOfficeTools());

async function compile(input: WorkbookSpecInput) {
  const parsed = parseWorkbookSpec(input);
  if (!parsed.ok) throw new Error(JSON.stringify(parsed.issues));
  return compileWorkbook(parsed.spec);
}

async function part(bytes: Uint8Array, path: string) {
  return (await (await JSZip.loadAsync(bytes)).file(path)?.async("string")) ?? "";
}

const formulas = (xml: string) => [...xml.matchAll(/<f\b[^>]*>([^<]*)<\/f>/g)].map((m) => m[1]);

const tableSpec: WorkbookSpecInput = {
  locale: "en-US",
  sheets: [
    {
      name: "S",
      title: false,
      cells: [
        { ref: "F1", value: "Sum" },
        { ref: "G1", formula: "SUM(T[[Price (USD)]])", style: { numFmt: "0" } },
      ],
      tables: [
        {
          name: "T",
          at: "A1",
          columns: [{ header: "Units" }, { header: "Price (USD)" }, { header: "A" }, { header: "B" }],
          rows: [
            [2, 3, { formula: "[@Units]*2" }, { formula: "[@[Price (USD)]]*[@Units]" }],
            [5, 6, { formula: "T[@Units]*2" }, { formula: 'IF([@Units]>1,"[@x]",0)' }],
          ],
        },
      ],
    },
  ],
};

describe("this-row references", () => {
  it("expands the short form to the stored form", () => {
    expect(expandThisRow("[@Units]*2", "T")).toBe("T[[#This Row],[Units]]*2");
    expect(expandThisRow("[@[Price (USD)]]*[@Units]", "T")).toBe("T[[#This Row],[Price (USD)]]*T[[#This Row],[Units]]");
    expect(expandThisRow("Sales[@Units]", "T")).toBe("Sales[[#This Row],[Units]]");
    expect(expandThisRow("[@['#]]", "T")).toBe("T[[#This Row],['#]]");
    expect(expandThisRow('IF(A1,"[@x]",[@y])', "T")).toBe('IF(A1,"[@x]",T[[#This Row],[y]])');
    expect(expandThisRow("T[[#This Row],[Units]]", "T")).toBe("T[[#This Row],[Units]]");
  });

  it("writes table formulas in the stored form", async () => {
    const xml = await part(await compile(tableSpec), "xl/worksheets/sheet1.xml");
    const fs = formulas(xml);
    expect(fs).toContain("T[[#This Row],[Units]]*2");
    expect(fs).toContain("T[[#This Row],[Price (USD)]]*T[[#This Row],[Units]]");
    expect(fs.some((f) => /(^|[^A-Za-z])\[@/.test(f.replace(/"[^"]*"/g, "")))).toBe(false);
  });

  withLibreOffice("computes this-row formulas without errors", async () => {
    const result = await buildWorkbook(tableSpec);
    expect(result.ok).toBe(true);
  });

  it("does not count a structured reference as a placeholder", () => {
    const parsed = parseWorkbookSpec(tableSpec);
    if (!parsed.ok) throw new Error("spec");
    expect(countPlaceholders(parsed.spec)).toBe(0);
  });
});

describe("this-row references without LibreOffice", () => {
  it("resolves them to cells of the same row for the built-in evaluator", async () => {
    const { plainThisRow } = await import("../src/xlsx/evaluate");
    const at = { row: 0, col: 0 };
    expect(plainThisRow("[@Units]*[@[Price (USD)]]", "T", ["Units", "Price (USD)"], at, 2)).toBe("A2*B2");
    expect(plainThisRow("T[[#This Row],[Units]]*2", "T", ["Units"], at, 3)).toBe("A3*2");
    expect(plainThisRow("Other[[#This Row],[Units]]", "T", ["Units"], at, 3)).toBe("Other[[#This Row],[Units]]");
  });

  it("fills their values when IronCalc evaluates", async () => {
    const result = await buildWorkbook(tableSpec, { recalc: "never", evaluate: "auto" });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    const xml = await part(result.bytes, "xl/worksheets/sheet1.xml");
    expect(/<c r="C2"[^>]*>.*?<v>4<\/v>/.test(xml)).toBe(true);
    expect(/<c r="D2"[^>]*>.*?<v>6<\/v>/.test(xml)).toBe(true);
  });
});

describe("date categories", () => {
  it("shows the cells' date format on the category axis", async () => {
    const { isDateFormat } = await import("../src/xlsx/compile");
    expect(isDateFormat("mmm yy")).toBe(true);
    expect(isDateFormat("yyyy-mm-dd")).toBe(true);
    expect(isDateFormat("#,##0")).toBe(false);
    expect(isDateFormat('0 "days"')).toBe(false);
    const months = ["2027-01-01", "2027-02-01", "2027-03-01"];
    const bytes = await compile({
      locale: "en-US",
      sheets: [
        {
          name: "Plan",
          title: false,
          cells: [
            ...months.map((m, i) => ({ ref: `${"BCD"[i]}1`, value: m, style: { numFmt: "mmm yy" } })),
            ...[10, 20, 30].map((v, i) => ({ ref: `${"BCD"[i]}2`, value: v, style: { numFmt: "#,##0" } })),
            { ref: "A2", value: "Cash" },
          ],
          charts: [{ type: "column", title: "Cash by month", anchor: "A4", categories: "B1:D1", series: [{ name: "Cash", values: "B2:D2" }] }],
        },
      ],
    });
    const zip = await JSZip.loadAsync(bytes);
    const chartPath = Object.keys(zip.files).find((p) => /^xl\/charts\/chart\d+\.xml$/.test(p))!;
    const xml = await zip.file(chartPath)!.async("string");
    const catAx = /<c:catAx>[\s\S]*?<\/c:catAx>|<c:dateAx>[\s\S]*?<\/c:dateAx>/.exec(xml)?.[0] ?? "";
    expect(catAx).toContain('formatCode="mmm yy"');
  });
});

describe("line charts", () => {
  it("draws straight lines and keeps category labels at the bottom", async () => {
    const bytes = await compile({
      locale: "en-US",
      sheets: [
        {
          name: "Plan",
          title: false,
          cells: [
            { ref: "A1", value: "Month" }, { ref: "B1", value: "Jan" }, { ref: "C1", value: "Feb" }, { ref: "D1", value: "Mar" },
            { ref: "A2", value: "Net cash (USD)" }, { ref: "B2", value: -50 }, { ref: "C2", value: 20 }, { ref: "D2", value: -10 },
          ],
          charts: [{ type: "line", title: "Net cash swings around zero", anchor: "A4", categories: "B1:D1", series: [{ name: "Net cash", values: "B2:D2" }] }],
        },
      ],
    });
    const zip = await JSZip.loadAsync(bytes);
    const chartPath = Object.keys(zip.files).find((p) => /^xl\/charts\/chart\d+\.xml$/.test(p))!;
    const xml = await zip.file(chartPath)!.async("string");
    expect(xml).toContain('<c:smooth val="0"/>');
    expect(/<c:catAx>[\s\S]*?<c:tickLblPos val="low"\/>[\s\S]*?<\/c:catAx>/.test(xml)).toBe(true);
  });
});

describe("dynamic-array formulas", () => {
  const spec: WorkbookSpecInput = {
    locale: "en-US",
    sheets: [
      {
        name: "S",
        title: false,
        cells: [
          { ref: "A1", value: "a" }, { ref: "B1", value: 1, role: "input", style: { numFmt: "0.0" } },
          { ref: "A2", value: "b" }, { ref: "B2", value: 2, role: "input", style: { numFmt: "0.0" } },
          { ref: "D1", value: "Lookup b" }, { ref: "E1", formula: 'XLOOKUP("b",A1:A2,B1:B2)', style: { numFmt: "0.0" } },
          { ref: "D2", value: "Sum over 1" }, { ref: "E2", formula: "SUM(FILTER(B1:B2,B1:B2>1))", style: { numFmt: "0.0" } },
        ],
      },
    ],
  };

  it("keeps the cell's format", async () => {
    const { isDynamicFormula } = await import("../src/xlsx/compile");
    expect(isDynamicFormula('XLOOKUP("b",A1:A2,B1:B2)')).toBe(true);
    expect(isDynamicFormula('IF(A1="SORT(x)",1,0)')).toBe(false);
    expect(isDynamicFormula("SUM(B1:B2)")).toBe(false);
    const xml = await part(await compile(spec), "xl/worksheets/sheet1.xml");
    expect(/<c r="E1" s="\d+"[^>]*><f t="array"/.test(xml)).toBe(true);
  });

  it.each(["never", "auto"] as const)("caches real results (recalc %s)", async (recalc) => {
    if (recalc === "auto" && !findOfficeTools()) return;
    const result = await buildWorkbook(spec, { recalc, evaluate: "auto" });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    const xml = await part(result.bytes, "xl/worksheets/sheet1.xml");
    expect(/<c r="E1"[^>]*><f t="array"[^>]*>[^<]*<\/f><v>2<\/v>/.test(xml)).toBe(true);
    expect(/<c r="E2"[^>]*><f t="array"[^>]*>[^<]*<\/f><v>2<\/v>/.test(xml)).toBe(true);
  });
});

describe("lint", () => {
  it("does not take period counts for hard-coded figures", async () => {
    const { hardCodedLiterals } = await import("../src/review/workbook-review");
    expect(hardCodedLiterals("=ROUND(Inputs!$C$5*(1+Inputs!$D$5)^11,0)")).toEqual([]);
    expect(hardCodedLiterals("=-IPMT($B$4/12,11,$B$5,$B$3)")).toEqual([]);
    expect(hardCodedLiterals("=EDATE($B$6,23)")).toEqual([]);
    expect(hardCodedLiterals("=CUMIPMT(B4/12,B5,B3,13,24,0)")).toEqual([]);
    // Rates and amounts are still found, also inside those functions.
    expect(hardCodedLiterals("=-IPMT(0.05/12,11,$B$5,250000)")).toEqual([0.05, 250000]);
    expect(hardCodedLiterals("=B3*(1+0.02)^B4")).toEqual([0.02]);
    expect(hardCodedLiterals("=B2*1.05^2")).toEqual([1.05]);
  });

  it("does not warn about a chart of a total row over time", async () => {
    const { reviewChartData } = await import("../src/xlsx/chart-data");
    const parsed = parseWorkbookSpec({
      locale: "en-US",
      sheets: [
        {
          name: "Plan",
          title: false,
          cells: [
            { ref: "A1", value: "Month", role: "header" }, { ref: "B1", value: "Jan", role: "header" }, { ref: "C1", value: "Feb", role: "header" },
            { ref: "A2", value: "Sales (USD)" }, { ref: "B2", value: 10, role: "input" }, { ref: "C2", value: 20, role: "input" },
            { ref: "A3", value: "Closing cash (USD)", role: "total" }, { ref: "B3", formula: "B2", role: "total" }, { ref: "C3", formula: "B3+C2", role: "total" },
          ],
          charts: [
            { type: "column", title: "Cash stays positive", anchor: "A6", categories: "B1:C1", series: [{ name: "Closing cash", values: "B3:C3" }] },
            { type: "column", title: "Sales and cash", anchor: "F6", categories: "A2:A3", series: [{ name: "Jan", values: "B2:B3" }] },
          ],
        },
      ],
    });
    if (!parsed.ok) throw new Error(JSON.stringify(parsed.issues));
    const found = reviewChartData(parsed.spec).filter((f) => /dwarfs/.test(f.message)).map((f) => f.path);
    expect(found).toEqual(["sheets[0].charts[1]"]);
  });
});

describe("number format presets", () => {
  it("names the whole-amount currency preset in the schema", async () => {
    const { NumberFormatSchema, numberFormatPreset } = await import("@vatsonai/office-spec");
    expect(NumberFormatSchema.description).toContain("currency:USD:0");
    expect(numberFormatPreset("currency:USD:0", "en-US")).toBe('"$"#,##0');
  });
});

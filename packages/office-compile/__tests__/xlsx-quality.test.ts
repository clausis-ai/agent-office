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

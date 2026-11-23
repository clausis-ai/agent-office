import { findOfficeTools } from "@vatsonai/office-render";
import { HU_WORKBOOK_SPEC } from "../../../test-fixtures/hu-workbook";
import { EXAMPLE_WORKBOOK_SPEC, parseWorkbookSpec, type WorkbookSpecInput } from "@vatsonai/office-spec";
import JSZip from "jszip";
import { describe, expect, it, onTestFinished } from "vitest";
import { buildWorkbook, compileWorkbook, evaluateWorkbookSpec, fillChartCaches, writeCachedValues } from "../src";

const withLibreOffice = it.skipIf(!findOfficeTools());

async function read(bytes: Uint8Array, part: string) {
  return (await (await JSZip.loadAsync(bytes)).file(part)?.async("string")) ?? "";
}

const cachedValue = (xml: string, ref: string) =>
  new RegExp(`<c r="${ref}"[^>]*>(?:<f>[^<]*</f>)?<v>([^<]*)</v>`).exec(xml)?.[1];

/** Number-cache points of every series in a chart part, in document order. */
function seriesPoints(chartXml: string): string[][] {
  return [...chartXml.matchAll(/<c:numCache>([\s\S]*?)<\/c:numCache>/g)].map((m) =>
    [...m[1].matchAll(/<c:v>([^<]*)<\/c:v>/g)].map((v) => v[1]),
  );
}

function spec(input: WorkbookSpecInput) {
  const parsed = parseWorkbookSpec(input);
  if (!parsed.ok) throw new Error(JSON.stringify(parsed.issues));
  return parsed.spec;
}

describe("cached values without LibreOffice (IronCalc)", () => {
  it("fills formula cells, table totals and the chart caches over formula series", async () => {
    const r = await buildWorkbook(HU_WORKBOOK_SPEC, { recalc: "never" });
    expect(r.ok, r.ok ? "" : r.feedback).toBe(true);
    if (!r.ok) return;
    expect(r.recalculated).toBe(false);
    expect(r.cachedValuesBy).toBe("ironcalc");

    const terv = await read(r.bytes, "xl/worksheets/sheet2.xml");
    // Same numbers LibreOffice computes for the golden spec.
    expect(cachedValue(terv, "C2")).toBe("3750000");
    expect(cachedValue(terv, "D2")).toBe("3375000");
    expect(cachedValue(terv, "G2")).toBe("828125");
    expect(cachedValue(terv, "C8")).toBe("27187500");
    expect(cachedValue(terv, "B8")).toBe("2175");
    // fullCalcOnLoad stays: Excel still recalculates on open.
    expect(await read(r.bytes, "xl/workbook.xml")).toContain('fullCalcOnLoad="1"');

    const [revenue, result] = seriesPoints(await read(r.bytes, "xl/charts/chart1.xml"));
    expect(revenue).toEqual(["3750000", "4062500", "4375000", "4687500", "5000000", "5312500"]);
    expect(result).toHaveLength(6);
    expect(result[0]).toBe("375000");
  }, 60_000);

  it("leaves placeholders and empty chart caches when evaluation is off or IronCalc is missing", async () => {
    // pnpm's bin shims put the hoisted store on NODE_PATH, which the child
    // would inherit; clear it so "/nonexistent-dir" really has no IronCalc.
    const nodePath = process.env.NODE_PATH;
    delete process.env.NODE_PATH;
    onTestFinished(() => {
      if (nodePath !== undefined) process.env.NODE_PATH = nodePath;
    });
    for (const opts of [{ evaluate: "never" as const }, { evaluateResolveFrom: "/nonexistent-dir" }]) {
      const r = await buildWorkbook(HU_WORKBOOK_SPEC, { recalc: "never", ...opts });
      expect(r.ok).toBe(true);
      if (!r.ok) return;
      expect(r.cachedValuesBy).toBeNull();
      expect(cachedValue(await read(r.bytes, "xl/worksheets/sheet2.xml"), "C2")).toBe("0");
      expect(seriesPoints(await read(r.bytes, "xl/charts/chart1.xml"))).toEqual([[], []]);
    }
  }, 60_000);

  it("reads text, logical and error results back typed, and keeps numbers typed as text as text", async () => {
    const s = spec({
      locale: "hu-HU",
      sheets: [
        {
          name: "Adatok",
          cells: [
            { ref: "A1", value: 2.5 },
            { ref: "A2", value: "Ügyfél & társa" },
            { ref: "B1", formula: "A1*1234567.891" },
            { ref: "B2", formula: 'A2&" Kft."' },
            { ref: "B3", formula: "A1>1" },
            { ref: "B4", formula: "A1/0" },
            { ref: "B5", formula: "123456789012*1000" },
          ],
        },
      ],
    });
    const evaluated = await evaluateWorkbookSpec(s);
    expect(evaluated).not.toBeNull();
    const values = evaluated!.values.get("Adatok")!;
    expect(values.get("B1")).toEqual({ t: "n", v: String(2.5 * 1234567.891) });
    expect(values.get("B2")).toEqual({ t: "str", v: "Ügyfél & társa Kft." });
    expect(values.get("B3")).toEqual({ t: "b", v: "1" });
    expect(values.has("B4")).toBe(false);
    // 15 significant digits survive (IronCalc's General would round past 1e11).
    expect(values.get("B5")).toEqual({ t: "n", v: "123456789012000" });
    expect(evaluated!.unevaluated).toBe(1);

    const { bytes, filled } = await writeCachedValues(await compileWorkbook(s), evaluated!.values);
    expect(filled).toBe(4);
    const xml = await read(bytes, "xl/worksheets/sheet1.xml");
    expect(xml).toMatch(/<c r="B2"[^>]* t="str"><f>[^<]*<\/f><v>Ügyfél &amp; társa Kft\.<\/v><\/c>/);
    expect(xml).toMatch(/<c r="B3"[^>]* t="b"><f>A1&gt;1<\/f><v>1<\/v><\/c>/);
    expect(cachedValue(xml, "B4")).toBe("0");
  }, 30_000);

  it("adds the formula points to partial number caches, keeps the engine's points and format code", async () => {
    const s = spec({
      locale: "hu-HU",
      sheets: [
        {
          name: "Havi adatok",
          cells: [
            { ref: "A1", value: "Hónap" },
            { ref: "B1", value: "Érték" },
            { ref: "C1", value: "Fix" },
            ...["jan.", "febr.", "márc."].flatMap((m, i) => [
              { ref: `A${i + 2}`, value: m },
              { ref: `C${i + 2}`, value: (i + 1) * 10 },
            ]),
            { ref: "B2", formula: "C2*2" },
            { ref: "B3", value: "n.a." },
            { ref: "B4", formula: "C4*2" },
          ],
          charts: [
            {
              type: "column",
              anchor: "E2",
              categories: "'Havi adatok'!A2:A4",
              series: [
                { name: "Érték", values: "'Havi adatok'!B2:B4" },
                { name: "Fix", values: "'Havi adatok'!C2:C4" },
              ],
            },
          ],
        },
      ],
    });
    const compiled = await compileWorkbook(s);
    const before = seriesPoints(await read(compiled, "xl/charts/chart1.xml"));
    // The engine caches the text cell as 0 and skips both formula cells.
    expect(before).toEqual([["0"], ["10", "20", "30"]]);

    const evaluated = await evaluateWorkbookSpec(s);
    const written = await writeCachedValues(compiled, evaluated!.values);
    const { bytes, filled } = await fillChartCaches(written.bytes);
    expect(filled).toBe(1);
    const chart = await read(bytes, "xl/charts/chart1.xml");
    expect(seriesPoints(chart)).toEqual([["20", "0", "60"], ["10", "20", "30"]]);
    expect(chart).toContain('<c:ptCount val="3"/><c:pt idx="0"><c:v>20</c:v></c:pt><c:pt idx="1"><c:v>0</c:v></c:pt><c:pt idx="2"><c:v>60</c:v></c:pt>');
    // Nothing to fill: the bytes come back untouched.
    expect((await fillChartCaches(bytes)).filled).toBe(0);
  }, 30_000);

  withLibreOffice("after a LibreOffice recalc the chart caches carry LibreOffice's values", async () => {
    const r = await buildWorkbook(HU_WORKBOOK_SPEC);
    expect(r.ok).toBe(true);
    if (!r.ok) return;
    expect(r.cachedValuesBy).toBe("libreoffice");
    const [revenue] = seriesPoints(await read(r.bytes, "xl/charts/chart1.xml"));
    expect(revenue).toEqual(["3750000", "4062500", "4375000", "4687500", "5000000", "5312500"]);
  }, 60_000);
});

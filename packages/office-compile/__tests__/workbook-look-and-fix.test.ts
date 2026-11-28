import { findOfficeTools } from "@vatsonai/office-render";
import {
  checkWorkbookSpec,
  EXAMPLE_WORKBOOK_SPEC,
  parseWorkbookSpec,
  type WorkbookSpec,
  type WorkbookSpecInput,
} from "@vatsonai/office-spec";
import { describe, expect, it, vi } from "vitest";
import {
  diffWorkbookSpecs,
  findingsFromWorkbookIssues,
  hardCodedLiterals,
  lookAndFixWorkbook,
  reviewWorkbookSpec,
  type WorkbookReviser,
  type WorkbookVisionReviewer,
  workbookTexts,
} from "../src";

const tools = findOfficeTools();
const withLibreOffice = it.skipIf(!tools);

function spec(input: WorkbookSpecInput): WorkbookSpec {
  const parsed = parseWorkbookSpec(input);
  if (!parsed.ok) throw new Error(JSON.stringify(parsed.issues));
  return parsed.spec;
}

const rules = (s: WorkbookSpec) => reviewWorkbookSpec(s).map((f) => `${f.rule} ${f.path}`);

const months = Array.from({ length: 18 }, (_, i) => [`2026-${String(i + 1).padStart(2, "0")}`, 100 + i]);

/** A sloppy draft: VAT typed into formulas, a typed total, unmarked inputs, a chart on the data. */
const sloppy: WorkbookSpecInput = {
  title: "Árajánlat",
  sheets: [
    {
      name: "Ajánlat",
      cells: [
        { ref: "A1", value: "Nettó ár" },
        { ref: "B1", value: 450_000 },
        { ref: "A2", value: "Bruttó ár" },
        { ref: "B2", formula: "=B1*1.27", style: { numFmt: '#,##0 "Ft"' } },
        { ref: "A3", value: "Összesen" },
        { ref: "B3", value: 571_500, role: "total", style: { numFmt: '#,##0 "Ft"' } },
        { ref: "C1", formula: "=ROUND(B1*12,2)" },
      ],
      charts: [{ type: "column", anchor: "A1", series: [{ values: "B1:B3" }] }],
    },
    {
      name: "Havi",
      merges: ["A3:B3"],
      tables: [{ at: "A1", columns: [{ header: "Hónap" }, { header: "Darab" }], rows: months }],
    },
  ],
};

describe("hardCodedLiterals", () => {
  it.each([
    ["=B3*0.27", [0.27]],
    ["=SUM(Terv!$C$2:$C$7)*1.05", [1.05]],
    ["=B2*5%", [0.05]],
    ['=IF(A1>450000,"Magas 2024 0.5",B1)', [450_000]],
    ["=ROUND(B3*Egysegar,2)", []],
    ["=LOG10(B2)+ATAN2(A1,A2)", []],
    ["=DATE(2026,1,1)", []],
    ["='Feltevések 2026'!B3*12/100", []],
    ["=[@Darab]*Egysegar", []],
    ["=B2*100%", []],
  ])("%s -> %j", (formula, expected) => {
    expect(hardCodedLiterals(formula)).toEqual(expected);
  });
});

describe("reviewWorkbookSpec", () => {
  it("finds nothing on the golden workbook", () => {
    const golden = spec(EXAMPLE_WORKBOOK_SPEC);
    expect(rules(golden)).toEqual([]);
    expect(findingsFromWorkbookIssues(checkWorkbookSpec(golden).filter((i) => i.severity === "warning"))).toEqual([]);
  });

  it("keys each draft mistake to its W-rule and spec path", () => {
    expect(rules(spec(sloppy))).toEqual([
      "W4 sheets[0].cells[1]",
      "W2 sheets[0].cells[3].formula",
      "W1 sheets[0].cells[5].value",
      "W4 sheets[0].cells[6]",
      "W3 sheets[0].cells",
      "W8 sheets[0].charts[0].title",
      "W8 sheets[0].charts[0].yAxis",
      "W8 sheets[0].charts[0].anchor",
      "W7 sheets[1].merges[0]",
      "W7 sheets[1].tables[0]",
      // B3 is the total: charting it with the lines it sums.
      "W8 sheets[0].charts[0]",
    ]);
  });

  it("names the unmarked inputs and the hard-coded constants", () => {
    const byRule = Object.fromEntries(reviewWorkbookSpec(spec(sloppy)).map((f) => [f.rule + f.path, f.message]));
    expect(byRule["W3sheets[0].cells"]).toContain("B1");
    expect(byRule["W2sheets[0].cells[3].formula"]).toContain("1.27");
    expect(byRule["W7sheets[1].tables[0]"]).toContain("freeze.rows to 1");
  });

  it("does not flag years, small counts or text columns", () => {
    const s = spec({
      sheets: [
        {
          name: "Lista",
          freeze: { rows: 1, cols: 0 },
          cells: [{ ref: "E1", value: 2026 }, { ref: "E2", value: 7 }],
          tables: [{ at: "A1", columns: [{ header: "Év" }, { header: "Fő" }, { header: "Név" }], rows: [[2025, 3, "Anna"], [2026, 4, "Béla"]] }],
        },
      ],
    });
    expect(rules(s)).toEqual([]);
  });

  it("does not ask for a number format on a link to a text cell, but does on a link to a number", () => {
    const s = spec({
      sheets: [
        {
          name: "Beállítások",
          cells: [
            { ref: "A1", value: "Szakasz", role: "header" },
            { ref: "A2", value: "Ajánlat", role: "label" },
            { ref: "B2", value: 0.5, role: "input", style: { numFmt: "0%" } },
            { ref: "C2", value: 25_000_000, role: "input", style: { numFmt: '#,##0 "Ft"' } },
          ],
        },
        {
          name: "Összesítő",
          cells: [
            { ref: "A1", formula: "'Beállítások'!A2", role: "link" },
            { ref: "A2", formula: "='Beállítások'!$A$1", role: "link" },
            { ref: "A3", formula: "Lista!A1", role: "link" },
            { ref: "B1", formula: "'Beállítások'!C2", role: "link" },
            { ref: "B2", formula: "'Beállítások'!A2:A3", role: "link" },
          ],
        },
        { name: "Lista", freeze: { rows: 1, cols: 0 }, tables: [{ at: "A1", columns: [{ header: "Név" }], rows: [["Anna"]] }] },
      ],
    });
    expect(rules(s).filter((r) => r.startsWith("W4"))).toEqual(["W4 sheets[1].cells[3]", "W4 sheets[1].cells[4]"]);
  });
});

/** What a good reviser would return for the sloppy draft. */
const fixed: WorkbookSpecInput = {
  ...sloppy,
  names: [{ name: "AfaKulcs", ref: "'Ajánlat'!$B$5" }],
  sheets: [
    {
      name: "Ajánlat",
      cells: [
        { ref: "A1", value: "Nettó ár", role: "label" },
        { ref: "B1", value: 450_000, role: "input", style: { numFmt: '#,##0 "Ft"' } },
        { ref: "A2", value: "Bruttó ár", role: "label" },
        { ref: "B2", formula: "=B1*(1+AfaKulcs)", style: { numFmt: '#,##0 "Ft"' } },
        { ref: "A3", value: "Összesen", role: "label" },
        { ref: "B3", formula: "=B2", role: "total", style: { numFmt: '#,##0 "Ft"' } },
        { ref: "A5", value: "ÁFA kulcs", role: "label" },
        { ref: "B5", value: 0.27, role: "input", style: { numFmt: "0%" } },
        { ref: "C1", formula: "=ROUND(B1*12,2)", style: { numFmt: '#,##0 "Ft"' } },
      ],
      charts: [{ type: "column", title: "Nettó és bruttó ár", anchor: "E1", yAxis: { numFmt: '#,##0 "Ft"' }, categories: "A1:A2", series: [{ values: "B1:B2" }] }],
    },
    {
      name: "Havi",
      freeze: { rows: 1, cols: 0 },
      tables: [{ at: "A1", columns: [{ header: "Hónap" }, { header: "Darab" }], rows: months }],
    },
  ],
};

describe("lookAndFixWorkbook (offline, no recalc)", () => {
  it("keeps a revision that fixes the findings and logs what changed", async () => {
    const revise = vi.fn<WorkbookReviser>(async () => fixed);
    const out = await lookAndFixWorkbook(sloppy, { recalc: "never", revise });
    expect(revise).toHaveBeenCalledTimes(1);
    expect(revise.mock.calls[0][0].feedback).toContain("WARN [W2] sheets[0].cells[3].formula");
    expect(out.rounds.map((r) => r.score)).toEqual([11, 0]);
    expect(out.findings).toEqual([]);
    expect(out.result.ok).toBe(true);
    expect(out.rounds[1].changes).toEqual([
      'sheet "Ajánlat" cells: 2 added, 7 edited',
      'sheet "Ajánlat" charts: 1 edited',
      'sheet "Havi" layout edited',
      "names: 1 added",
    ]);
  });

  it("drops an unparsable or empty revision and returns the first build", async () => {
    const bad = await lookAndFixWorkbook(sloppy, { recalc: "never", revise: async () => ({ sheets: [] }) });
    expect(bad.rounds[1].rejected).toMatch(/^revision does not parse/);
    expect(bad.result.ok).toBe(true);
    expect(bad.findings).toHaveLength(11);

    const same = await lookAndFixWorkbook(sloppy, { recalc: "never", revise: async ({ spec }) => JSON.parse(JSON.stringify(spec)) });
    expect(same.rounds[1].rejected).toBe("revision changed nothing");
  });

  it("does not call the reviser on a clean workbook", async () => {
    const revise = vi.fn<WorkbookReviser>();
    const out = await lookAndFixWorkbook(EXAMPLE_WORKBOOK_SPEC, { recalc: "never", revise });
    expect(revise).not.toHaveBeenCalled();
    expect(out.rounds).toHaveLength(1);
  });

  it("reports a vision reviewer with no LibreOffice instead of failing", async () => {
    const vision = vi.fn<WorkbookVisionReviewer>();
    const out = await lookAndFixWorkbook(EXAMPLE_WORKBOOK_SPEC, { tools: null, vision });
    expect(vision).not.toHaveBeenCalled();
    expect(out.rounds[0].visionError).toMatch(/LibreOffice not available/);
  });
});

const divByEmpty: WorkbookSpecInput = {
  sheets: [
    {
      name: "Mutatók",
      cells: [
        { ref: "A1", value: "Árbevétel", role: "label" },
        { ref: "B1", value: 1_200_000, role: "input", style: { numFmt: '#,##0 "Ft"' } },
        { ref: "A2", value: "Létszám", role: "label" },
        { ref: "B2", role: "input", note: "Hiányzik: a bérszámfejtésből" },
        { ref: "A3", value: "Egy főre jutó árbevétel", role: "label" },
        { ref: "B3", formula: "=B1/B2", style: { numFmt: '#,##0 "Ft"' } },
      ],
    },
  ],
};

describe("lookAndFixWorkbook (LibreOffice recalc)", () => {
  withLibreOffice("turns a #DIV/0! into a W6 error on its spec path and keeps the guarded revision", async () => {
    const revise = vi.fn<WorkbookReviser>(async ({ spec: s }) => {
      const next = structuredClone(s);
      next.sheets[0].cells[5].formula = '=IF(B2>0,B1/B2,"")';
      return next;
    });
    const vision = vi.fn<WorkbookVisionReviewer>(async () => [
      { rule: "W9", path: "sheets[0].cells[3]", severity: "warning", message: "Létszám is empty; say where it comes from" },
      { rule: "D5", path: "(deck)", severity: "warning", message: "not a workbook rule" },
    ]);
    const out = await lookAndFixWorkbook(divByEmpty, { tools, revise, vision, maxRounds: 1 });

    const first = out.rounds[0].findings.filter((f) => f.rule === "W6");
    expect(first).toHaveLength(1);
    expect(first[0]).toMatchObject({ path: "sheets[0].cells[5]", severity: "error", source: "render" });
    expect(first[0].message).toContain("#DIV/0!");
    expect(revise.mock.calls[0][0].feedback).toContain("ERROR [W6]");

    expect(vision).toHaveBeenCalledTimes(2);
    expect(vision.mock.calls[0][0].pages.length).toBeGreaterThan(0);
    expect(vision.mock.calls[0][0].checklist).toContain("W9");
    expect(out.visionUsed).toBe(true);

    expect(out.rounds[1].rejected).toBeUndefined();
    expect(out.result.ok).toBe(true);
    // B2 (head count) stays empty in the guarded revision: the empty-input check names it.
    expect(out.findings.map((f) => `${f.rule} ${f.source}`)).toEqual(["W3 machine", "W9 vision"]);
    expect(out.rounds.map((r) => r.score)).toEqual([102, 2]);
  }, 120_000);
});

describe("diffWorkbookSpecs", () => {
  it("is key-order insensitive and names sheet adds, removals and reorders", () => {
    const a = spec(EXAMPLE_WORKBOOK_SPEC);
    const reverseKeys = (v: unknown): unknown =>
      Array.isArray(v) ? v.map(reverseKeys) : v && typeof v === "object" ? Object.fromEntries(Object.entries(v).reverse().map(([k, x]) => [k, reverseKeys(x)])) : v;
    const reordered = reverseKeys(a) as WorkbookSpecInput;
    expect(diffWorkbookSpecs(a, spec(reordered))).toEqual([]);
    const [inputs, plan] = EXAMPLE_WORKBOOK_SPEC.sheets;
    const b = spec({ ...EXAMPLE_WORKBOOK_SPEC, sheets: [plan, inputs, { name: "Új", cells: [{ ref: "A1", value: "x" }] }] });
    expect(diffWorkbookSpecs(a, b)).toEqual(['added sheet "Új"', "sheets reordered"]);
    const two = spec({ sheets: [{ name: "A", cells: [{ ref: "A1", value: 1 }] }, { name: "B", cells: [{ ref: "A1", value: "x" }] }] });
    const one = spec({ sheets: [{ name: "A", cells: [{ ref: "A1", value: 2 }] }] });
    expect(diffWorkbookSpecs(two, one)).toEqual(['sheet "A" cells: 1 edited', 'removed sheet "B"']);
  });
});

describe("lookAndFixWorkbook with a writing style", () => {
  const styled: WorkbookSpecInput = {
    title: "Kulcsfontosságú mutatók",
    sheets: [
      {
        name: "Összesítő",
        cells: [
          { ref: "A1", value: "Bevétel — havi bontás", role: "header" },
          { ref: "A2", value: "Nettó", role: "label", note: "Önnek kell kitöltenie" },
          { ref: "B2", value: 1000, role: "input", style: { numFmt: '#,##0 "Ft"' } },
          { ref: "B3", formula: "=B2*2", style: { numFmt: '#,##0 "Ft"' } },
        ],
        tables: [{ at: "D1", columns: [{ header: "Tétel" }, { header: "Összeg" }], rows: [["Díjazás", 5], ["Bérleti díj", 7]] }],
        charts: [{ type: "column", title: "Kulcsfontosságú tételek", anchor: "D6", categories: "'Összesítő'!D2:D3", series: [{ name: "Összeg", values: "'Összesítő'!E2:E3" }], yAxis: { numFmt: "#,##0" } }],
      },
    ],
  };
  const style = { bannedTerms: ["kulcsfontosságú", "díj"] };

  it("lists every visible text and never a formula", () => {
    const paths = workbookTexts(spec(styled)).map(([p]) => p);
    expect(paths).toEqual([
      "title",
      "sheets[0].name",
      "sheets[0].cells[0]",
      "sheets[0].cells[1]",
      "sheets[0].cells[1].note",
      "sheets[0].tables[0].columns[0].header",
      "sheets[0].tables[0].columns[1].header",
      "sheets[0].tables[0].rows[0][0]",
      "sheets[0].tables[0].rows[1][0]",
      "sheets[0].charts[0].title",
      "sheets[0].charts[0].series[0].name",
    ]);
  });

  it("adds no finding and never revises for style without a style", async () => {
    const revise = vi.fn<WorkbookReviser>(async ({ spec: s }) => s);
    const plain = await lookAndFixWorkbook(styled, { recalc: "never", revise });
    expect(plain.findings.filter((f) => f.rule.startsWith("S"))).toEqual([]);
    const nullStyle = await lookAndFixWorkbook(styled, { recalc: "never", style: null, revise: null as never });
    expect(nullStyle.findings).toEqual(plain.findings);
  });

  it("finds nothing for a style target yet: writing-style checks ship in v0.2", async () => {
    const withStyle = await lookAndFixWorkbook(styled, { recalc: "never" as const, style });
    const without = await lookAndFixWorkbook(styled, { recalc: "never" as const });
    expect(withStyle.findings.filter((f) => f.rule.startsWith("S"))).toEqual([]);
    expect(withStyle.findings).toEqual(without.findings);
  });

});

import { describe, expect, it } from "vitest";

import { numberFormatPreset, parseDeckSpec, parseWorkbookSpec, type SpecIssue } from "../src";

const issues = (r: { ok: true; warnings: SpecIssue[] } | { ok: false; issues: SpecIssue[] }) => (r.ok ? r.warnings : r.issues);
const has = (r: Parameters<typeof issues>[0], text: RegExp) => issues(r).some((i) => text.test(i.message));

describe("number format presets", () => {
  it.each([
    ["currency", "hu-HU", '#,##0 "Ft"'],
    ["currency:EUR", "de-DE", '#,##0.00 "€"'],
    ["currency:USD:0", "en-US", '"$"#,##0'],
    ["thousands", "en-US", '#,##0.0,"k"'],
    ["millions", "en-US", '#,##0.0,,"M"'],
    ["percent:1", "en-US", "0.0%"],
    ["decimal:3", "en-US", "#,##0.000"],
    ["date", "de-DE", "dd.mm.yyyy"],
    ["0.00", "en-US", "0.00"],
  ])("%s in %s is %s", (code, locale, out) => {
    expect(numberFormatPreset(code, locale)).toBe(out);
  });

  it("resolves presets in cell styles, table columns and chart axes", () => {
    const r = parseWorkbookSpec({
      locale: "en-US",
      sheets: [
        {
          name: "A",
          cells: [{ ref: "D1", value: 1, style: { numFmt: "percent" } }],
          tables: [{ at: "A1", columns: [{ header: "Name" }, { header: "Amount", numFmt: "thousands" }], rows: [["x", 1000]] }],
          charts: [{ type: "column", anchor: "F1", categories: "A!A2:A2", series: [{ name: "Amount", values: "A!B2:B2" }], yAxis: { numFmt: "currency:EUR" } }],
        },
      ],
    });
    expect(r.ok).toBe(true);
    if (!r.ok) return;
    const sheet = r.spec.sheets[0]!;
    expect((sheet.cells[0]!.style as { numFmt?: string }).numFmt).toBe("0%");
    expect(sheet.tables![0]!.columns[1]!.numFmt).toBe('#,##0.0,"k"');
    expect(sheet.charts![0]!.yAxis?.numFmt).toContain("€");
  });
});

describe("workbook depth checks", () => {
  const base = (extra: object) => ({ sheets: [{ name: "A", cells: [{ ref: "A1", value: 1 }, { ref: "A2", value: 2 }], ...extra }] });

  it("needs exactly one series on a waterfall", () => {
    const r = parseWorkbookSpec(base({ charts: [{ type: "waterfall", anchor: "C1", categories: "A!A1:A2", series: [{ name: "x", values: "A!A1:A2" }, { name: "y", values: "A!A1:A2" }] }] }));
    expect(has(r, /waterfall/i)).toBe(true);
  });

  it("refuses a secondary axis on every series", () => {
    const r = parseWorkbookSpec(base({ charts: [{ type: "column", anchor: "C1", categories: "A!A1:A2", series: [{ name: "x", values: "A!A1:A2", secondaryAxis: true }] }] }));
    expect(has(r, /secondary/i)).toBe(true);
  });

  it("needs a one-row or one-column sparkline range", () => {
    expect(has(parseWorkbookSpec(base({ sparklines: [{ at: "C1", range: "A1:B2" }] })), /sparkline/i)).toBe(true);
    expect(has(parseWorkbookSpec(base({ sparklines: [{ at: "C1", range: "A1:A2" }] })), /sparkline/i)).toBe(false);
  });

  it("says rowsFrom was not loaded when nothing loaded it", () => {
    const r = parseWorkbookSpec({ sheets: [{ name: "A", tables: [{ at: "A1", columns: [{ header: "x" }], rows: [], rowsFrom: "/workspace/x.csv" }] }] });
    expect(r.ok).toBe(false);
    expect(has(r, /were not loaded/)).toBe(true);
  });

  it("accepts a validation list from a defined name", () => {
    const r = parseWorkbookSpec({ names: [{ name: "Regions", ref: "'A'!$A$1:$A$2" }], ...base({ validations: [{ range: "B1:B2", type: "list", source: "Regions" }] }) });
    expect(r.ok).toBe(true);
  });
});

describe("deck depth kinds", () => {
  it("accepts quote, agenda, comparison and KPI slides", () => {
    const r = parseDeckSpec({
      title: "x",
      slides: [
        { kind: "quote", quote: "It works.", attribution: "A customer" },
        { kind: "agenda", title: "Agenda", items: ["One", { title: "Two", icon: "users" }], current: 1 },
        { kind: "comparison", title: "Options", options: ["A", "B"], rows: [{ criterion: "Cost", values: ["Low", true] }], highlight: 0 },
        { kind: "kpis", title: "Figures", items: [{ value: "12%", label: "Margin", trend: "up" }, { value: "40", label: "Clients" }] },
      ],
    });
    expect(r.ok).toBe(true);
  });

  it("flags comparison rows of the wrong length", () => {
    const r = parseDeckSpec({ title: "x", slides: [{ kind: "comparison", title: "Options", options: ["A", "B"], rows: [{ criterion: "Cost", values: ["Low"] }] }] });
    expect(issues(r).length).toBeGreaterThan(0);
  });
});

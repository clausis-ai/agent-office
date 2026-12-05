import { renameInFormula, shiftFormula, editWorkbook, editDocument, editDeck } from "../src/index";
import { OfficePackage } from "../src/package";
import { parsePlan } from "../src/result";
import { entryData, readEntries } from "../src/zip";
import { z } from "zod";
import { handDocument, handWorkbook, zipOf } from "./fixtures";

describe("formula refs", () => {
  const ins = { kind: "insert", at: 5, count: 2 } as const;
  const del = { kind: "delete", at: 5, count: 2 } as const;

  it("shifts refs and ranges on the edited sheet only", () => {
    expect(shiftFormula("SUM(A1:A10)+B5+$C$7", { sheet: "Data" }, "Data", ins)).toBe("SUM(A1:A12)+B7+$C$9");
    expect(shiftFormula("Other!A6+A6", { sheet: "Data" }, "Other", ins)).toBe("Other!A8+A6");
    expect(shiftFormula("'My data'!B5", { sheet: "Summary" }, "My data", ins)).toBe("'My data'!B7");
    expect(shiftFormula("SUM(A1:A10)+B5", { sheet: "Data" }, "Data", del)).toBe("SUM(A1:A8)+#REF!");
    expect(shiftFormula("SUM(A5:A6)", { sheet: "Data" }, "Data", del)).toBe("SUM(#REF!)");
  });

  it("leaves strings, functions, whole columns and structured refs alone", () => {
    expect(shiftFormula('IF(A6>0,"A6",LOG10(A6))', { sheet: "S" }, "S", ins)).toBe('IF(A8>0,"A6",LOG10(A8))');
    expect(shiftFormula("SUM(A:A)+SUM(Table1[Sales])", { sheet: "S" }, "S", ins)).toBe("SUM(A:A)+SUM(Table1[Sales])");
    expect(shiftFormula("SUM(3:6)", { sheet: "S" }, "S", ins)).toBe("SUM(3:8)");
  });

  it("renames sheets and quotes when needed", () => {
    expect(renameInFormula("Data!A1+'Data'!B2+Other!C3", "Data", "Sales 2026")).toBe("'Sales 2026'!A1+'Sales 2026'!B2+Other!C3");
    expect(renameInFormula("'It''s'!A1", "It's", "Plain")).toBe("Plain!A1");
  });
});

describe("package layer", () => {
  it("saves an unchanged package with the same bytes per entry", () => {
    const src = handWorkbook();
    const { bytes, changes } = new OfficePackage(src).save();
    expect(changes.changed).toEqual([]);
    const a = readEntries(src);
    const b = readEntries(bytes);
    expect(b.map((e) => e.name)).toEqual(a.map((e) => e.name));
    for (let i = 0; i < a.length; i++) expect(Buffer.from(entryData(b[i]!))).toEqual(Buffer.from(entryData(a[i]!)));
  });

  it("rejects files that are not the right kind with a clear error", async () => {
    const notZip = new TextEncoder().encode("hello");
    expect(await editWorkbook(notZip, { ops: [{ op: "set_cell", sheet: "A", ref: "A1", value: 1 }] })).toMatchObject({ ok: false });
    const r = await editDocument(handWorkbook(), { ops: [{ op: "replace_text", find: "a", replace: "b" }] });
    expect(r.ok).toBe(false);
    const d = await editDeck(handDocument(), { ops: [{ op: "delete_slide", slide: 1 }] });
    expect(d.ok).toBe(false);
    expect(zipOf({ "a.txt": "x" }).length).toBeGreaterThan(0);
  });

  it("rejects an invalid plan with the zod path", async () => {
    const r = await editWorkbook(handWorkbook(), { ops: [{ op: "set_cel", sheet: "Data" }] });
    expect(r.ok).toBe(false);
    if (!r.ok) expect(r.error).toMatch(/ops\.0/);
  });

  it("names a symbol in an issue path instead of throwing", () => {
    const schema = z.object({}).superRefine((_, ctx) => {
      ctx.addIssue({ code: "custom", message: "bad field", path: ["ops", 0, Symbol("field")] });
    });
    const r = parsePlan(schema, {});
    expect(r.ok).toBe(false);
    if (!r.ok) expect(r.error).toBe("The edit plan is not valid: ops.0.Symbol(field): bad field");
  });
});

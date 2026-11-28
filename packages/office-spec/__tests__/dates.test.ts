import { describe, expect, it } from "vitest";
import { isDateFormat, isoDateSerial, looksLikeDateText, parseWorkbookSpec, type WorkbookSpecInput } from "../src";

describe("isoDateSerial", () => {
  it("gives Excel serials for ISO days and date-times", () => {
    expect(isoDateSerial("2026-11-14")).toBe(46340);
    expect(isoDateSerial("1900-03-01")).toBe(61);
    expect(isoDateSerial("2026-11-14T12:00")).toBe(46340.5);
    expect(isoDateSerial(" 2026-11-14 06:00:00 ")).toBe(46340.25);
  });

  it("refuses impossible days, Excel's phantom-leap range and non-ISO text", () => {
    for (const t of ["2026-02-30", "2026-13-01", "1900-02-28", "2026-11-14T24:00", "2026.11.14.", "14.11.2026", "2026-1-5", "46340"]) {
      expect(isoDateSerial(t), t).toBeNull();
    }
  });
});

describe("isDateFormat", () => {
  it("sees dates and times, not quoted or bracketed letters", () => {
    for (const f of ["yyyy.mm.dd.", "d.m.yyyy", "dd/mm/yyyy", "hh:mm", "[h]:mm", "[$-40E]yyyy. mmmm d."]) expect(isDateFormat(f), f).toBe(true);
    for (const f of ['#,##0 "Ft"', "0.0%", '#,##0 "days"', "[Red]#,##0", "@", "General", "#,##0", undefined]) expect(isDateFormat(f), String(f)).toBe(false);
  });
});

describe("looksLikeDateText", () => {
  it("flags locale-typed days and leaves ISO, numbers and quarter labels alone", () => {
    for (const t of ["2026.11.14.", "2026. 11. 14.", "14.11.2026", "14/11/2026", "2026. november 14.", "2026-1-5"]) expect(looksLikeDateText(t), t).toBe(true);
    for (const t of ["2026-11-14", "1.234.567", "III. negyedév", "2026", "12.5", "Q4 2026"]) expect(looksLikeDateText(t), t).toBe(false);
  });
});

function parse(input: WorkbookSpecInput) {
  const r = parseWorkbookSpec(input);
  if (!r.ok) throw new Error(JSON.stringify(r.issues));
  return r;
}

describe("normalizeWorkbookSpec: ISO dates become real dates", () => {
  it("free cells: unformatted -> serial + locale format; date format -> serial; other formats keep text", () => {
    const r = parse({
      locale: "cs-CZ",
      styles: [{ id: "day", numFmt: "yyyy.mm.dd." }, { id: "plain", bold: true }],
      sheets: [
        {
          name: "Lap",
          cells: [
            { ref: "A1", value: "2026-11-14", role: "input" },
            { ref: "A2", value: "2026-11-14", style: { numFmt: "dd.mm.yyyy", bold: true } },
            { ref: "A3", value: "2026-11-14", style: { numFmt: "@" } },
            { ref: "A4", value: "2026-11-14", style: "day" },
            { ref: "A5", value: "2026-11-14", style: "plain" },
            { ref: "A6", value: "2026-02-30" },
          ],
        },
      ],
    });
    const cells = r.spec.sheets[0].cells;
    expect(cells[0]).toMatchObject({ value: 46340, style: { numFmt: "d.m.yyyy" }, role: "input" });
    expect(cells[1]).toMatchObject({ value: 46340, style: { numFmt: "dd.mm.yyyy", bold: true } });
    expect(cells[2].value).toBe("2026-11-14");
    expect(cells[3]).toMatchObject({ value: 46340, style: "day" });
    expect(cells[4].value).toBe("2026-11-14");
    expect(cells[5].value).toBe("2026-02-30");
  });

  it("tables: a date column converts; an all-ISO unformatted column gets the locale format; mixed text stays", () => {
    const r = parse({
      sheets: [
        {
          name: "Lap",
          tables: [
            {
              at: "A1",
              columns: [{ header: "Határidő", numFmt: "yyyy.mm.dd." }, { header: "Kezdés" }, { header: "Megjegyzés" }, { header: "Szöveg", numFmt: "@" }],
              rows: [
                ["2026-11-14", "2026-01-05", "2026-11-14", "2026-11-14"],
                [46341, null, "folyamatban", "2026-11-15"],
                [{ formula: "A2+1" }, "2026-01-06", "", ""],
              ],
            },
          ],
        },
      ],
    });
    const t = r.spec.sheets[0].tables![0];
    expect(t.rows.map((row) => row[0])).toEqual([46340, 46341, { formula: "A2+1" }]);
    expect(t.rows.map((row) => row[1])).toEqual([46027, null, 46028]);
    expect(t.columns[1].numFmt).toBe("mm/dd/yyyy");
    expect(t.rows.map((row) => row[2])).toEqual(["2026-11-14", "folyamatban", ""]);
    expect(t.columns[2].numFmt).toBeUndefined();
    expect(t.rows.map((row) => row[3])).toEqual(["2026-11-14", "2026-11-15", ""]);
  });

  it("warns on locale-typed dates (W4 'stored as text'), not on ISO ones", () => {
    const r = parse({
      sheets: [
        {
          name: "Lap",
          cells: [
            { ref: "A1", value: "2026.11.14." },
            { ref: "A2", value: "2026-11-14" },
            { ref: "A3", value: "III. negyedév" },
          ],
          tables: [{ at: "C1", columns: [{ header: "Zárás" }], rows: [["14.11.2026"], ["2026-11-14"]] }],
        },
      ],
    });
    const dateWarnings = r.warnings.filter((w) => /date stored as text/.test(w.message));
    expect(dateWarnings.map((w) => w.path)).toEqual(["sheets[0].cells[0].value", "sheets[0].tables[0].rows[0][0]"]);
  });
});

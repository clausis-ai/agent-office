import { describe, expect, it } from "vitest";
import { csvText, writeCsv } from "../src";

describe("writeCsv", () => {
  it("writes CRLF by default and a BOM only for non-ASCII text, with an optional header row", () => {
    const bytes = writeCsv([["a", 1], ["b", 2]], { header: ["Name", "Count"] });
    expect(new TextDecoder("utf-8", { ignoreBOM: true }).decode(bytes)).toBe("Name,Count\r\na,1\r\nb,2\r\n");
    expect([...writeCsv([["Café", 1]]).slice(0, 3)]).toEqual([0xef, 0xbb, 0xbf]);
    expect([...writeCsv([["a"]], { bom: true }).slice(0, 3)]).toEqual([0xef, 0xbb, 0xbf]);
  });

  it("can drop the BOM and use LF", () => {
    const text = new TextDecoder().decode(writeCsv([["x"]], { bom: false, lineEnding: "\n" }));
    expect(text).toBe("x\n");
  });

  it("quotes per RFC 4180", () => {
    expect(csvText([['say "hi"', "a,b", "two\nlines", " pad", "plain"]])).toBe('"say ""hi""","a,b","two\nlines"," pad",plain\r\n');
    expect(csvText([["a;b", "a,b"]], { delimiter: ";" })).toBe('"a;b";a,b\r\n');
    expect(csvText([["a\tb", "c"]], { delimiter: "\t", guardFormulas: false })).toBe('"a\tb"\tc\r\n');
  });

  it("writes null, undefined, booleans, numbers and dates", () => {
    const d = new Date(Date.UTC(2026, 2, 31));
    const t = new Date(Date.UTC(2026, 2, 31, 14, 5));
    expect(csvText([[null, undefined, true, false, -1.5, Number.NaN, d, t]])).toBe(
      ",,TRUE,FALSE,-1.5,,2026-03-31,2026-03-31T14:05:00.000Z\r\n",
    );
  });

  it("formats numbers and dates by locale when asked", () => {
    const d = new Date(Date.UTC(2026, 2, 31));
    expect(csvText([[1234.5, d]], { locale: "de-DE", delimiter: ";" })).toBe("1234,5;31.03.26\r\n");
    // A decimal comma under a comma delimiter is quoted, not split.
    expect(csvText([[0.25]], { locale: "de-DE" })).toBe('"0,25"\r\n');
  });

  it("guards text that a spreadsheet would run as a formula", () => {
    const row = ["=SUM(A1:A2)", "+1+cmd", "-2+3", "@cmd", "\tx", "\rx", "safe", -3];
    expect(csvText([row])).toBe(`'=SUM(A1:A2),'+1+cmd,'-2+3,'@cmd,'\tx,"'\rx",safe,-3\r\n`);
    expect(csvText([["=1+1"]], { guardFormulas: false })).toBe("=1+1\r\n");
    expect(csvText([], { header: ["=x"] })).toBe("'=x\r\n");
  });

  it("writes international phone numbers as given, and still guards a + cell with anything that could run", () => {
    const phones = ["+44 20 7946 0101", "+36 1 234 5678", "+1 (555) 010-0199", "+49-30-1234567", "+33.1.23.45.67.89"];
    expect(csvText([phones])).toBe(`${phones.join(",")}\r\n`);
    const unsafe = ["+1+cmd", "+44 20 A1", "+1|calc", "+HYPERLINK(1)", "+SUM(1;2)", "+ 1", "+1 2+3", "+12/3*4"];
    expect(csvText([unsafe]).split(",").every((cell) => cell.startsWith("'") || cell.startsWith(`"'`))).toBe(true);
    expect(csvText([["-2 3", "-1200.50", "+3"]])).toBe(`'-2 3,-1200.50,+3\r\n`);
  });

  it("returns an empty file for no rows", () => {
    expect(csvText([])).toBe("");
    expect(writeCsv([]).length).toBe(0);
  });
});

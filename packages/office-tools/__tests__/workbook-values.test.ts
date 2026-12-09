import { describe, expect, it } from "vitest";

import { compactValues, readableNumber, spillCells } from "../src/create";

describe("computed values for the model", () => {
  it("shows stored numbers without float noise", () => {
    expect(readableNumber("4920.86516612882")).toBe("4920.87");
    expect(readableNumber("0.0123456")).toBe("0.01235");
    expect(readableNumber("12")).toBe("12");
    expect(readableNumber("1523.5")).toBe("1523.5");
    expect(readableNumber("Revenue")).toBe("Revenue");
  });

  it("gives every sheet room and keeps total rows", () => {
    const months = Array.from({ length: 24 }, (_, i) => `M${i + 1}`);
    const row = (label: string) => [label, ...months.map((_, i) => String(1000 + i))].join(" | ");
    const big = ["[Sheet: Detail]", ["Line", ...months].join(" | "), ...Array.from({ length: 60 }, (_, i) => row(`Line ${i + 1}`)), row("Total cost"), row("Closing cash")].join("\n");
    const small = "[Sheet: Summary]\nMeasure | Value\nRevenue | 10";
    const out = compactValues(`${small}\n${big}\n${small.replace("Summary", "Notes")}`, 2000);
    expect(out).toContain("[Sheet: Summary]");
    expect(out).toContain("[Sheet: Notes]");
    expect(out).toMatch(/^Total cost \|/m);
    expect(out).toMatch(/^Closing cash \|/m);
    expect(out).toMatch(/rows not shown/);
    expect(out).toContain("... 15 more ...");
    expect(out.length).toBeLessThan(2400);
  });

  it("names the cells whose formula spills", () => {
    const spec = { sheets: [{ name: "Data", cells: [{ ref: "G2", formula: "SORT(B2:B4,1,-1)" }, { ref: "E1", formula: "XLOOKUP(1,A:A,B:B)" }, { ref: "E2", formula: "SUM(FILTER(B2:B4,B2:B4>1))" }] }, { name: "My sheet", cells: [{ ref: "A1", formula: "=UNIQUE(A2:A9)" }] }] };
    expect(spillCells(spec)).toEqual(["Data!G2", "'My sheet'!A1"]);
  });
});

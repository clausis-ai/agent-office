import fc from "fast-check";
import { describe, expect, it } from "vitest";
import { thisRowRefs, unknownColumns } from "../src/check-workbook.js";

const OLD = /\[@(?:\[([^\]]+)\]|([^[\]]+))\]/g;
const viaRegex = (s: string) => [...s.matchAll(OLD)].map((m) => ({ ref: m[0], name: m[1] ?? m[2] ?? "" }));

describe("thisRowRefs", () => {
  it("finds [@x] and [@[x]] references", () => {
    expect([...thisRowRefs("=[@Qty]*[@[Unit price]]+[@[a[b]]")]).toEqual([
      { ref: "[@Qty]", name: "Qty" },
      { ref: "[@[Unit price]]", name: "Unit price" },
      { ref: "[@[a[b]]", name: "a[b" },
    ]);
  });

  it("matches the old regular expression on any text of brackets, @ and letters", () => {
    fc.assert(
      fc.property(fc.array(fc.constantFrom("[", "]", "@", "a", " ", "'"), { maxLength: 40 }).map((a) => a.join("")), (s) => {
        expect([...thisRowRefs(s)]).toEqual(viaRegex(s));
      }),
      { numRuns: 5000, seed: 20261205 },
    );
  });

  it("stays linear on a long run of [@[ (no slow regular expression on model input)", () => {
    const attack = "[@[".repeat(40_000) + "x]" + "[@[\\".repeat(20_000);
    const t0 = performance.now();
    expect(unknownColumns(attack, ["Qty"])).toBeNull();
    expect(unknownColumns(attack + "[@Qty][@[Tax]]", ["Qty", "Total"])).toEqual({ ref: "[@[Tax]]", fix: "[@[Qty]]" });
    expect(performance.now() - t0).toBeLessThan(500);
  });
});

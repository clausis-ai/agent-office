// The library's shape and the checks themselves: every scenario is
// well-formed, the 13 benchmark briefs keep their ids, every input file builds,
// and each check tells a right file from a wrong one. No model, no LibreOffice.

import assert from "node:assert/strict";
import { test } from "node:test";

import { buildDocument, buildWorkbook } from "@vatsonai/office-compile";

import { checkScenario, containsAny, inventedNumbers, normaliseDigits, parseCsv, sourceNumbers } from "./checks.ts";
import { buildInput, INPUTS } from "./inputs.ts";
import { LEGACY_IDS, SCENARIOS } from "./scenarios.ts";

const byId = (id: string) => {
  const s = SCENARIOS.find((x) => x.id === id);
  assert.ok(s, id);
  return s;
};

test("ids are unique kebab-case and the 13 benchmark ids are kept", () => {
  const ids = SCENARIOS.map((s) => s.id);
  assert.equal(new Set(ids).size, ids.length);
  for (const id of ids) assert.match(id, /^[a-z0-9]+(-[a-z0-9]+)*$/);
  assert.equal(LEGACY_IDS.length, 13);
  for (const id of LEGACY_IDS) assert.equal(byId(id).legacy, true, id);
  assert.equal(SCENARIOS.filter((s) => s.legacy).length, 13);
});

test("coverage: about 60 scenarios, every file type, every variant, Hungarian briefs", () => {
  assert.ok(SCENARIOS.length >= 55, `${SCENARIOS.length} scenarios`);
  for (const type of ["xlsx", "docx", "pptx", "csv"]) assert.ok(SCENARIOS.some((s) => s.type === type), type);
  for (const variant of ["full-data", "no-data", "input-file", "edit"]) assert.ok(SCENARIOS.some((s) => s.variant === variant), variant);
  assert.ok(SCENARIOS.filter((s) => s.lang === "hu").length >= 10);
});

test("every scenario has a brief and at least one expectation; inputs where the variant needs one", () => {
  for (const s of SCENARIOS) {
    assert.ok(s.brief.length > 40, s.id);
    assert.ok(Object.keys(s.expect).length > 0, s.id);
    const needsInput = s.variant === "edit" || s.variant === "input-file";
    assert.equal(!!s.input, needsInput, s.id);
    if (s.input) assert.ok(INPUTS[s.input], `${s.id}: unknown input ${s.input}`);
    if (s.variant === "no-data") assert.ok(s.expect.minPlaceholders || s.expect.noInventedNumbers, `${s.id}: no-data needs a placeholder or invented-figure check`);
    if (s.expect.results) assert.equal(s.type, "xlsx", `${s.id}: results are workbook checks`);
    if (s.expect.csvHeaders || s.expect.csvRows !== undefined) assert.equal(s.type, "csv", s.id);
  }
});

test("every input file builds", async () => {
  for (const [key, source] of Object.entries(INPUTS)) {
    const bytes = await buildInput(source);
    assert.ok(bytes.length > 50, key);
  }
});

test("digit normalising and matching", () => {
  assert.equal(normaliseDigits("1,250,000 and 1 250 000 and 2,480.00"), "1250000 and 1250000 and 2480.00");
  assert.ok(containsAny("Revenue 35,000 EUR", "35000"));
  assert.ok(containsAny("Total: 1.25M EUR", "1250000|1.25"));
  assert.ok(!containsAny("Total: 3,5 EUR", "3500"));
  // A leading zero is a decimal, never a thousands group: 0.025 stays 0.025.
  assert.equal(normaliseDigits("type 2.5% or 0.025"), "type 2.5% or 0.025");
});

test("CSV parse: quotes, BOM and semicolons", () => {
  assert.deepEqual(parseCsv('﻿a,b\n"x, y",2\n'), [["a", "b"], ["x, y", "2"]]);
  assert.deepEqual(parseCsv("a;b\r\n1;2\r\n"), [["a", "b"], ["1", "2"]]);
});

test("invented figures: brief figures and scale words pass, new ones do not", () => {
  const allowed = sourceNumbers("Revenue was 1.2M EUR, costs 380k; rent 3 500 Ft. 6 millió Ft.");
  assert.deepEqual(inventedNumbers("Revenue 1,200,000 EUR, costs 380,000, rent 3 500 Ft, 6 000 000 Ft, in 2027", allowed), []);
  assert.deepEqual(inventedNumbers("Margin 412,000 EUR and [[Revenue 2026]]", allowed), ["412000"]);
  assert.deepEqual(inventedNumbers("Share of the total: 100%", allowed), []);
});

test("invented figures: values worked out from one or two given figures pass, new ones do not", () => {
  const report = sourceNumbers("Revenue: Station 61,200 EUR, Market 48,900, Campus 37,400. Costs were 82% of revenue overall.");
  // Total of the listed shops, costs at 82% of it, and the margin left.
  assert.deepEqual(inventedNumbers("Total revenue 147,500 EUR, costs 120,950, margin 26,550, Station share 41.5%", report), []);
  const pitch = sourceNumbers("Raising 1.5M EUR seed: 60% product, 30% sales, 10% operations. Target 400,000 units in 220 stores.");
  assert.deepEqual(inventedNumbers("Product 900,000, sales 450,000, operations 150,000; about 1,818 units a store", pitch), []);
  const quote = sourceNumbers("3 days at 650 EUR a day, 12 laptops at 45 EUR each, a network check for 900 EUR.");
  const table = (unitTotal: string) => `Item | Quantity | Unit price | Amount\nSupport | 3 | €650 | €1,950\nLaptops | 12 | €45 | €540\nNetwork check | 1 | €900 | €900\nTotal | 16 | ${unitTotal} | €3,390`;
  // The amount column's total is a formula result; a total of the unit prices is a meaningless figure.
  assert.deepEqual(inventedNumbers(table(""), quote), []);
  assert.deepEqual(inventedNumbers(table("€1,595"), quote), ["1595"]);
  // A figure no arithmetic on the brief gives is still invented.
  const training = sourceNumbers("A refund within 30 days with a receipt; call a manager above 100 EUR. A quiz with 3 questions.");
  assert.deepEqual(inventedNumbers("A customer asks for a 180 EUR refund", training), ["180"]);
  assert.deepEqual(inventedNumbers("Margin 412,000 EUR", report), ["412000"]);
  // A comparison of two derived figures the file shows: 32 x 60 x 36 = 69,120 against 60 x 950 = 57,000.
  const laptops = sourceNumbers("Buy 60 laptops at 950 EUR each, or lease at 32 EUR a laptop a month for 36 months.");
  assert.deepEqual(inventedNumbers("Option A costs 57,000 EUR. Option B costs 69,120 EUR. Buying is 12,120 EUR cheaper.", laptops), []);
  // A wrong difference (11,120) is still flagged.
  assert.deepEqual(inventedNumbers("Option A costs 57,000 EUR. Option B costs 69,120 EUR. Buying is 11,120 EUR cheaper.", laptops), ["11120"]);
});

test("an edit check fails on the unedited input and passes on the edited file", async () => {
  const s = byId("edit-fill-template");
  const before = await buildInput(INPUTS["supplier-template"]!);
  const r0 = await checkScenario(s, before, { madeBy: "office__edit_document", inputBytes: before });
  assert.equal(r0.pass, false);
  assert.ok(r0.items.find((i) => i.id === "maxPlaceholders" && !i.pass));
  const source = INPUTS["supplier-template"]!;
  assert.equal(source.format, "document");
  const filled = JSON.stringify(source.spec)
    .replace("[[Supplier name]]", "Birchwood Paper Ltd")
    .replace("[[Registered address]]", "7 Canal Street, Leeds LS1 4AB")
    .replace("[[VAT number]]", "GB987654321")
    .replace("[[Contact person]]", "Hannah Cole")
    .replace("[[Contact e-mail]]", "hannah.cole@example.com")
    .replace("[[Payment terms]]", "30 days")
    .replace("[[Start date]]", "1 February 2028");
  const after = await buildDocument(JSON.parse(filled));
  assert.ok(after.ok);
  const r1 = await checkScenario(s, after.bytes, { madeBy: "office__edit_document", inputBytes: before });
  assert.deepEqual(r1.items.filter((i) => !i.pass), []);
  const rebuilt = await checkScenario(s, after.bytes, { madeBy: "office__create_document", inputBytes: before });
  assert.ok(rebuilt.items.find((i) => i.id === "keepsInput" && !i.pass), "a rebuilt file does not keep the input");
});

test("workbook checks read formulas, cached results and the totals row", async () => {
  const s = byId("edit-add-rows");
  const before = await buildInput(INPUTS.orders!);
  const r0 = await checkScenario(s, before, { madeBy: "office__edit_workbook" });
  assert.ok(r0.items.find((i) => i.id === "results" && !i.pass), "the unedited total is 2,180, not 3,580");
  const source = INPUTS.orders!;
  assert.equal(source.format, "workbook");
  const spec = structuredClone(source.spec);
  const table = spec.sheets[0]!.tables![0]!;
  table.rows.push(["SO-1004", "Harbour Florist", 25, 18, { formula: "C5*D5" }], ["SO-1005", "Summit Yoga", 10, 95, { formula: "C6*D6" }]);
  const after = await buildWorkbook(spec);
  assert.ok(after.ok);
  const r1 = await checkScenario(s, after.bytes, { madeBy: "office__edit_workbook" });
  // Cached results need LibreOffice or IronCalc; without either the compiler writes 0s.
  const failed = r1.items.filter((i) => !i.pass).map((i) => i.id);
  assert.deepEqual(failed, after.cachedValuesBy ? [] : ["results"]);
  const t = await checkScenario({ ...s, expect: { totalsRow: true } }, after.bytes);
  assert.equal(t.pass, true);
});

test("Hungarian briefs need Hungarian text", async () => {
  const s = byId("hu-edit-prices");
  const doc = await buildDocument({ title: "Price list", blocks: [{ kind: "paragraph", text: "Desk 72,000, Coat stand 14,500" }] });
  assert.ok(doc.ok);
  const r = await checkScenario({ ...s, type: "docx", expect: {} }, doc.bytes);
  assert.ok(r.items.find((i) => i.id === "language" && !i.pass));
});

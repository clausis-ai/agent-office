import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { describe, expect, it } from "vitest";
import {
  CONVENTION_LOCALES,
  DESIGN_RULES,
  EXAMPLE_DECK_SPEC,
  LONG_ITEM_WORDS,
  localeConventions,
  localeTag,
  parseDeckSpec,
  reviewChecklist,
  rulesFor,
  DEFAULT_LOCALE,
  parseWorkbookSpec,
} from "../src";

const DOC = readFileSync(
  fileURLToPath(new URL("../../../docs/design-rules.md", import.meta.url)),
  "utf8",
);

describe("design rule catalogue", () => {
  it("has unique ids and rules for every format", () => {
    const ids = DESIGN_RULES.map((r) => r.id);
    expect(new Set(ids).size).toBe(ids.length);
    for (const f of ["workbook", "deck", "document"] as const) expect(rulesFor(f).length).toBeGreaterThan(0);
    for (const r of DESIGN_RULES) expect(r.checkedBy.length).toBeGreaterThan(0);
  });

  it("stays in step with docs/design-rules.md", () => {
    const docIds = [...DOC.matchAll(/^\| ([WDP]\d+) \|/gm)].map((m) => m[1]);
    expect(docIds.sort()).toEqual(DESIGN_RULES.map((r) => r.id).sort());
    for (const r of DESIGN_RULES) {
      const row = DOC.split("\n").find((l) => l.startsWith(`| ${r.id} |`)) ?? "";
      expect(row, r.id).toContain(`**${r.title}.**`);
      expect(row, r.id).toContain(`| ${r.checkedBy.join(", ")} |`);
    }
    for (const locale of CONVENTION_LOCALES) expect(DOC, locale).toContain(locale);
  });

  it("builds the vision checklist from vision-checkable rules only", () => {
    const deck = reviewChecklist("deck");
    expect(deck).toContain("D2 Pick the slide kind");
    expect(deck).not.toContain("D9 ");
    const doc = reviewChecklist("document");
    expect(doc.split("\n")).toHaveLength(3);
  });
});

describe("locale conventions", () => {
  it("keeps each locale's own conventions (no Hungarian defaults on other locales)", () => {
    expect(localeConventions("hu-HU")).toMatchObject({ language: "Hungarian", moneyFormat: '#,##0 "Ft"' });
    expect(localeConventions("cs-CZ")).toMatchObject({ language: "Czech", dateFormat: "d.m.yyyy", moneyFormat: '#,##0 "Kč"' });
    expect(localeConventions("cs").language).toBe("Czech");
    expect(localeConventions(undefined)).toMatchObject({ language: "English", dateFormat: "mm/dd/yyyy" });
    expect(localeConventions("en-GB").moneyFormat).toBeUndefined();
    expect(localeConventions("fi-FI")).toMatchObject({ language: "English", dateFormat: "yyyy-mm-dd" });
    for (const l of CONVENTION_LOCALES.filter((x) => !x.startsWith("hu"))) {
      expect(localeConventions(l).moneyFormat ?? "", l).not.toContain("Ft");
    }
  });
});

describe("localeTag", () => {
  it("turns a UI locale into a full tag, en-US when unknown", () => {
    expect(localeTag("cs")).toBe("cs-CZ");
    expect(localeTag("SR")).toBe("sr-RS");
    expect(localeTag("hu-HU")).toBe("hu-HU");
    expect(localeTag("en")).toBe("en-US");
    expect(localeTag("en-GB")).toBe("en-GB");
    expect(localeTag(null)).toBe("en-US");
    expect(localeTag(" ")).toBe("en-US");
    expect(localeTag("fi")).toBe("en-US");
    for (const l of CONVENTION_LOCALES) expect(localeTag(l)).toBe(l);
  });
});

describe("default prose rules", () => {
  it("are scorecard-only: never on the vision checklist, so never a reviser round", () => {
    const prose = DESIGN_RULES.filter((r) => r.checkedBy.includes("scorecard"));
    expect(prose.map((r) => r.id).sort()).toEqual(["D10", "P4", "W10"]);
    for (const r of prose) {
      expect(r.checkedBy).toEqual(["scorecard"]);
      expect(reviewChecklist(r.format)).not.toContain(`${r.id} `);
    }
    expect(DESIGN_RULES.find((r) => r.id === "P4")?.rule).toContain(`${LONG_ITEM_WORDS} words`);
  });
});

describe("checklist hygiene", () => {
  const all = [reviewChecklist("workbook"), reviewChecklist("deck"), reviewChecklist("document")];
  it("has no em dashes and fits a small token budget", () => {
    for (const p of all) {
      expect(p).not.toContain("—");
      expect(p.length).toBeLessThan(6000);
    }
  });
});

describe("English defaults", () => {
  it("defaults every locale to en-US", () => {
    expect(DEFAULT_LOCALE).toBe("en-US");
    expect(localeTag(undefined)).toBe("en-US");
    expect(localeConventions(undefined)).toEqual(localeConventions("en-US"));
    const deck = parseDeckSpec({ title: "T", slides: [{ kind: "title", title: "T" }] });
    expect(deck.ok && deck.spec.lang).toBe("en-US");
    const book = parseWorkbookSpec({ title: "T", sheets: [{ name: "S", cells: [{ ref: "A1", value: 1 }] }] });
    expect(book.ok && book.spec.locale).toBe("en-US");
  });
});

describe("golden deck follows the machine-checkable deck rules", () => {
  it("opens with a title, closes with closing, never three bullet slides in a row", () => {
    const parsed = parseDeckSpec(EXAMPLE_DECK_SPEC);
    expect(parsed.ok).toBe(true);
    if (!parsed.ok) return;
    const kinds = parsed.spec.slides.map((s) => s.kind);
    expect(kinds[0]).toBe("title");
    expect(kinds.at(-1)).toBe("closing");
    expect(kinds.join(",")).not.toMatch(/bullets,bullets,bullets/);
  });
});

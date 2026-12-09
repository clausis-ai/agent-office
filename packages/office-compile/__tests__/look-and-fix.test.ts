import { findOfficeTools } from "@vatsonai/office-render";
import { type DeckSpec, type DeckSpecInput, EXAMPLE_DECK_SPEC, parseDeckSpec, reviewChecklist } from "@vatsonai/office-spec";
import { describe, expect, it, vi } from "vitest";
import {
  diffDeckSpecs,
  type DeckReviser,
  findingsFromIssues,
  formatFindings,
  lookAndFixDeck,
  reviewDeckSpec,
  scoreFindings,
  styleFixCounts,
} from "../src";

const tools = findOfficeTools();
const withLibreOffice = it.skipIf(!tools);

function spec(input: DeckSpecInput): DeckSpec {
  const parsed = parseDeckSpec(input);
  if (!parsed.ok) throw new Error(JSON.stringify(parsed.issues));
  return parsed.spec;
}

const rules = (s: DeckSpec) => reviewDeckSpec(s).map((f) => `${f.rule} ${f.path}`);

const bulletsDeck: DeckSpecInput = {
  title: "Értékesítési terv",
  slides: [
    { kind: "title", title: "Értékesítési terv 2027" },
    { kind: "bullets", title: "Piac", bullets: ["A piac nő", "Két új versenytárs"] },
    { kind: "bullets", title: "Ügyfelek", bullets: ["Három szegmens", "A KKV-k a legnagyobbak"] },
    { kind: "bullets", title: "Csatornák", bullets: ["Partnerek", "Közvetlen értékesítés"] },
    { kind: "bullets", title: "Csapat", bullets: ["Két új értékesítő", "Egy új ügyfélmenedzser"] },
    { kind: "closing", title: "Köszönöm a figyelmet!" },
  ],
};

describe("reviewDeckSpec", () => {
  it("flags the golden deck's thank-you close and figure-heavy bullets, nothing else", () => {
    expect(rules(spec(EXAMPLE_DECK_SPEC))).toEqual(["D5 slides[2]", "D6 slides[9].title"]);
  });

  it("finds placeholders but leaves Roman numerals and <4% alone", () => {
    const s = spec({
      title: "T",
      slides: [
        { kind: "title", title: "A XX. század öröksége", subtitle: "2026. III. negyedév" },
        { kind: "bullets", title: "Ajánlat [Ügyfél neve] részére", bullets: ["Ár: XXX Ft", "Határidő: TBD", "Lemorzsolódás <4%"] },
        { kind: "stat", title: "Fő mutató", stats: [{ value: "<4%", caption: "lemorzsolódás" }], notes: "lorem ipsum dolor" },
      ],
    });
    expect(rules(s)).toEqual([
      "D8 slides[1].title",
      "D8 slides[1].bullets[0]",
      "D8 slides[1].bullets[1]",
      "D8 slides[2].notes",
    ]);
  });

  it("flags three bullet slides in a row, a bullet-heavy deck and a thanks-only close", () => {
    expect(rules(spec(bulletsDeck))).toEqual(["D2 slides[3]", "D2 (deck)", "D6 slides[5].title"]);
  });

  it("accepts a close that carries the ask, and asks for sections in long decks", () => {
    const s = spec({
      title: "T",
      slides: [
        { kind: "title", title: "Cím" },
        ...Array.from({ length: 9 }, (_, i) => ({ kind: "stat" as const, title: `Mutató ${i}`, stats: [{ value: `${i}`, caption: "db" }] })),
        { kind: "closing", title: "Köszönjük!", subtitle: "Kérjük, hagyják jóvá a keretet november 15-ig." },
      ],
    });
    expect(rules(s)).toEqual(["D6 (deck)"]);
  });

  it("flags low-contrast accents against the paper", () => {
    const s = spec({ title: "T", theme: { colors: { accent: "F3F4F6", paper: "FFFFFF" } }, slides: [{ kind: "title", title: "Cím" }] });
    expect(rules(s)).toEqual(["D4 theme.colors.accent"]);
  });
});

describe("findingsFromIssues", () => {
  it("keys spec and compiler issues by rule and marks render mismatches unfixable", () => {
    const f = findingsFromIssues(
      [
        { path: "theme.colors", severity: "warning", message: "ink on paper has contrast 2.1:1" },
        { path: "slides[3].bullets", severity: "warning", message: "Bullets overflow the slide even at 14 pt" },
        { path: "slides[4].rows", severity: "warning", message: "12 rows; keep at most 8 or move detail to an appendix" },
        { path: "slides[4].rows", severity: "warning", message: "Table does not fit the slide even at 12 pt" },
        { path: "slides[2].title", severity: "warning", message: "Title has 80 characters; keep it under 60" },
        { path: "slides[7].image.src", severity: "warning", message: "Image could not be loaded" },
        { path: "slides", severity: "warning", message: "Rendered 9 pages for 10 slides" },
      ],
      "compile",
    );
    expect(f.map((x) => `${x.rule}:${x.source}:${x.fixable}`)).toEqual([
      "D4:compile:true",
      "D3:compile:true",
      "D7:compile:true",
      "D3:compile:true",
      "D1:compile:true",
      "D8:compile:true",
      "D3:render:false",
    ]);
    expect(scoreFindings(f)).toBe(6);
    expect(formatFindings(f.slice(0, 1))).toBe("WARN [D4] theme.colors: ink on paper has contrast 2.1:1");
  });
});

describe("diffDeckSpecs", () => {
  it("names kind changes, item counts, added and removed slides", () => {
    const a = spec(bulletsDeck);
    const b: DeckSpec = {
      ...a,
      slides: [
        a.slides[0],
        { ...a.slides[1], kind: "stat", stats: [{ value: "+12%", caption: "piacnövekedés" }] } as DeckSpec["slides"][number],
        { ...a.slides[2], bullets: ["Három szegmens"] } as DeckSpec["slides"][number],
        a.slides[4],
        { ...a.slides[5], title: "Következő lépések", subtitle: "Döntés a keretről pénteken" } as DeckSpec["slides"][number],
      ],
    };
    expect(diffDeckSpecs(a, b)).toEqual([
      "slide slide-2: bullets -> stat",
      "slide slide-3 (bullets): 2 -> 1 items",
      'slide slide-6 (closing): title "Köszönöm a figyelmet!" -> "Következő lépések"',
      "removed slide slide-4 (bullets)",
    ]);
  });
});

/** A reviser that fixes the D2/D6 findings the way a model would. */
const fixRhythmAndClose: DeckReviser = async ({ spec: s }) => ({
  ...s,
  slides: s.slides.map((slide) =>
    slide.id === "slide-3"
      ? { id: slide.id, kind: "stat", title: "Ügyfelek", stats: [{ value: "3", caption: "szegmens" }, { value: "12", caption: "ügyfél" }] }
      : slide.id === "slide-5"
        ? { id: slide.id, kind: "timeline", title: "Csapatbővítés", steps: [{ label: "Q1", title: "Két értékesítő" }, { label: "Q2", title: "Ügyfélmenedzser" }] }
        : slide.kind === "closing"
          ? { ...slide, title: "Következő lépések", subtitle: "Döntés a 2027-es keretről november 15-ig" }
          : slide,
  ),
});

describe("lookAndFixDeck (offline, no render)", () => {
  it("returns the first build untouched with no reviser", async () => {
    const r = await lookAndFixDeck(bulletsDeck, { render: "never" });
    expect(r.result.ok).toBe(true);
    expect(r.rounds).toHaveLength(1);
    expect(r.findings.map((f) => f.rule)).toEqual(["D2", "D2", "D6"]);
    expect(r.visionUsed).toBe(false);
  });

  it("applies a revision that clears the findings, logs the changes and stops when clean", async () => {
    const revise = vi.fn(fixRhythmAndClose);
    const r = await lookAndFixDeck(bulletsDeck, { render: "never", revise });
    expect(revise).toHaveBeenCalledTimes(1);
    expect(revise.mock.calls[0][0].feedback).toContain("[D2] slides[3]");
    expect(r.rounds.map((x) => x.score)).toEqual([3, 0]);
    expect(r.rounds[1].changes).toEqual([
      "slide slide-3: bullets -> stat",
      "slide slide-5: bullets -> timeline",
      'slide slide-5 (timeline): title "Csapat" -> "Csapatbővítés"',
      'slide slide-6 (closing): title "Köszönöm a figyelmet!" -> "Következő lépések"',
    ]);
    expect(r.findings).toEqual([]);
    expect(r.result.ok && r.result.spec.slides[2].kind).toBe("stat");
  });

  it("drops a revision that does not parse or scores worse, keeping the best build", async () => {
    const broken = await lookAndFixDeck(bulletsDeck, { render: "never", revise: async () => ({ title: "x", slides: [] }) });
    expect(broken.rounds[1].rejected).toMatch(/^revision does not parse/);
    expect(broken.result.ok && broken.result.spec.slides).toHaveLength(6);

    const worse = await lookAndFixDeck(bulletsDeck, {
      render: "never",
      revise: async ({ spec: s }) => ({ ...s, slides: [...s.slides.slice(0, -1), { kind: "bullets", title: "Lépések", bullets: ["TBD", "Ár: XXX Ft"] }] }),
    });
    expect(worse.rounds[1].rejected).toMatch(/scores worse/);
    expect(worse.result.ok && worse.result.spec.slides.at(-1)?.kind).toBe("closing");
  });

  it("runs at most two rounds and stops on a no-op revision", async () => {
    let n = 0;
    const r = await lookAndFixDeck(bulletsDeck, {
      render: "never",
      maxRounds: 5,
      revise: async ({ spec: s }) => ({ ...s, slides: s.slides.map((x, i) => (i === 1 ? { ...x, title: `Piac ${++n}` } : x)) }),
    });
    expect(r.rounds.map((x) => x.round)).toEqual([0, 1, 2]);

    const noop = await lookAndFixDeck(bulletsDeck, { render: "never", revise: async ({ spec: s }) => s });
    expect(noop.rounds[1].rejected).toBe("revision changed nothing");
  });

  it("never calls the vision reviewer without rendered slides", async () => {
    const vision = vi.fn(async () => []);
    await lookAndFixDeck(bulletsDeck, { render: "never", vision });
    expect(vision).not.toHaveBeenCalled();
  });
});

describe("lookAndFixDeck with LibreOffice", () => {
  withLibreOffice("feeds rendered slides and the fixed checklist to the vision reviewer, keeps only its rule ids", async () => {
    const vision = vi.fn(async ({ slides, checklist }: { slides: Uint8Array[]; checklist: string }) => {
      expect(slides).toHaveLength(6);
      expect(slides[0].subarray(1, 4)).toEqual(new Uint8Array([0x50, 0x4e, 0x47]));
      expect(checklist).toBe(reviewChecklist("deck"));
      return [
        { rule: "D1", path: "slides[1].title", severity: "warning" as const, message: "Topic label, not a takeaway" },
        { rule: "D9", path: "slides[1]", severity: "warning" as const, message: "not a vision rule" },
        { rule: "W1", path: "x", severity: "warning" as const, message: "wrong format" },
      ];
    });
    const r = await lookAndFixDeck(bulletsDeck, { dpi: 30, vision, tools });
    expect(r.visionUsed).toBe(true);
    expect(vision).toHaveBeenCalledTimes(1);
    expect(r.findings.filter((f) => f.source === "vision").map((f) => f.rule)).toEqual(["D1"]);
  }, 120_000);

  withLibreOffice("degrades to machine checks when the vision reviewer throws", async () => {
    const r = await lookAndFixDeck(bulletsDeck, {
      dpi: 30,
      tools,
      vision: async () => {
        throw new Error("deployment not configured");
      },
    });
    expect(r.rounds[0].visionError).toBe("deployment not configured");
    expect(r.visionUsed).toBe(false);
    expect(r.findings.map((f) => f.rule)).toEqual(["D2", "D2", "D6"]);
  }, 120_000);
});

describe("lookAndFixDeck with a writing style", () => {
  const styledDeck: DeckSpecInput = {
    title: "Negyedéves áttekintés",
    slides: [
      { kind: "title", title: "Negyedéves áttekintés" },
      { kind: "bullets", title: "Kulcsfontosságú eredmények", bullets: ["Önnek is látható a növekedés", "A költség — végre — csökkent"] },
      { kind: "closing", title: "Következő lépések", subtitle: "Döntés a jövő héten" },
    ],
  };
  const style = { bannedTerms: ["kulcsfontosságú"] };

  it("adds no finding and never revises for style without a style", async () => {
    const revise = vi.fn<DeckReviser>(async ({ spec: s }) => s);
    const plain = await lookAndFixDeck(styledDeck, { render: "never", revise });
    expect(plain.findings.filter((f) => f.rule.startsWith("S"))).toEqual([]);
    expect(revise).not.toHaveBeenCalled();
    const nullStyle = await lookAndFixDeck(styledDeck, { render: "never", style: null });
    expect(nullStyle.findings).toEqual(plain.findings);
  });

  it("finds nothing for a style target yet: writing-style checks ship in v0.2", async () => {
    const withStyle = await lookAndFixDeck(styledDeck, { render: "never" as const, style });
    const without = await lookAndFixDeck(styledDeck, { render: "never" as const });
    expect(withStyle.findings.filter((f) => f.rule.startsWith("S"))).toEqual([]);
    expect(withStyle.findings).toEqual(without.findings);
  });

  it("counts no style fix without a style", async () => {
    const plain = await lookAndFixDeck(styledDeck, { render: "never" });
    expect(styleFixCounts(plain.rounds, plain.findings)).toEqual({});
    const styled = await lookAndFixDeck(styledDeck, { render: "never", style });
    expect(styleFixCounts(styled.rounds, styled.findings)).toEqual({});
  });
});

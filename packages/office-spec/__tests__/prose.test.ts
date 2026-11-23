import { describe, expect, it } from "vitest";
import { FILLER_PHRASES, isHeadlineCase, LONG_ITEM_WORDS, proseStats, type StyleText } from "../src";

const deckPaths = {
  isTitle: (p: string) => /\.(title|heading)$/.test(p),
  isItem: (p: string) => /\.bullets\[\d+\]$/.test(p),
};

describe("proseStats", () => {
  it("counts nothing in plain business prose", () => {
    const texts: StyleText[] = [
      ["slides[0].title", "A bevétel 12%-kal nőtt"],
      ["slides[0].bullets[0]", "Az új ügyfelek a harmadik negyedévben érkeztek."],
    ];
    const s = proseStats(texts, { lang: "hu", ...deckPaths });
    expect(s).toMatchObject({ filler: 0, headlineCase: 0, emDashes: 0, longItems: 0, per1000: 0 });
    expect(s.words).toBe(11);
  });

  it("counts English filler and repeats, case-insensitive", () => {
    const texts: StyleText[] = [
      ["p1", "It is important to note that the numbers are seamless. In conclusion, a good year."],
      ["p2", "In conclusion, the goal plays a crucial role."],
    ];
    const s = proseStats(texts, { lang: "en-US" });
    expect(s.filler).toBe(5);
    expect(s.fillerSamples).toEqual(["it is important to note", "in conclusion", "seamless", "plays a crucial role"]);
  });

  it("ships an English list only; other languages count nothing without an injected list", () => {
    expect(Object.keys(FILLER_PHRASES)).toEqual(["en"]);
    const texts: StyleText[] = [["p1", "It is important to note that this stays English."]];
    expect(proseStats(texts, { lang: "en" }).fillerSamples).toEqual(["it is important to note"]);
    for (const lang of ["hu", "cs", "hr", "sk", "pl", "de"]) expect(proseStats(texts, { lang }).filler, lang).toBe(0);
  });

  it("counts an injected list instead of the built-in one, stems of 5+ letters with suffixes", () => {
    const texts: StyleText[] = [["p1", "Es ist wichtig zu beachten: ganzheitliche Ansätze und ganzheitlich gedacht, für Kunden. It is worth noting."]];
    const s = proseStats(texts, { lang: "de-DE", fillerPhrases: ["es ist wichtig zu beachten", "ganzheitlich", "und"] });
    // "und" is short, so it must stand alone: "Kunden" does not count.
    expect(s.filler).toBe(4);
    expect(s.fillerSamples).toEqual(["es ist wichtig zu beachten", "ganzheitlich", "und"]);
    // The injected list replaces the built-in one, also for English.
    expect(proseStats(texts, { lang: "en", fillerPhrases: [] }).filler).toBe(0);
  });

  it("flags Hungarian headline-case titles on title paths only", () => {
    const texts: StyleText[] = [
      ["slides[0].title", "Éves Pénzügyi Összefoglaló"],
      ["slides[0].bullets[0]", "Éves Pénzügyi Összefoglaló"],
    ];
    expect(proseStats(texts, { lang: "hu", ...deckPaths })).toMatchObject({ headlineCase: 1, headlineSamples: ["Éves Pénzügyi Összefoglaló"] });
    expect(proseStats(texts, { lang: "en", ...deckPaths }).headlineCase).toBe(0);
  });

  it("flags Czech and Croatian headline-case titles too, other languages not", () => {
    const cs: StyleText[] = [
      ["slides[0].title", "Plán Prodeje Na Rok 2026"],
      ["slides[1].title", "Plán prodeje na rok 2026"],
      ["slides[1].bullets[0]", "Roční Finanční Přehled"],
    ];
    expect(proseStats(cs, { lang: "cs-CZ", ...deckPaths })).toMatchObject({ headlineCase: 1, headlineSamples: ["Plán Prodeje Na Rok 2026"] });
    const hr: StyleText[] = [
      ["slides[0].title", "Godišnji Financijski Pregled"],
      ["slides[1].title", "Godišnji financijski pregled"],
    ];
    expect(proseStats(hr, { lang: "hr", ...deckPaths })).toMatchObject({ headlineCase: 1, headlineSamples: ["Godišnji Financijski Pregled"] });
    expect(proseStats(hr, { lang: "de", ...deckPaths }).headlineCase).toBe(0);
    expect(proseStats(hr, { lang: "en", ...deckPaths }).headlineCase).toBe(0);
  });

  it("flags Slovak and Polish headline-case titles, proper names left alone", () => {
    const sk: StyleText[] = [
      ["slides[0].title", "Ročný Finančný Prehľad Za Rok 2026"],
      ["slides[1].title", "Ročný finančný prehľad za rok 2026"],
      ["slides[2].title", "Spolupráca so Slovenskou sporiteľňou v Bratislave"],
      ["slides[2].bullets[0]", "Tržby Podľa Regiónov"],
    ];
    expect(proseStats(sk, { lang: "sk-SK", ...deckPaths })).toMatchObject({
      headlineCase: 1,
      headlineSamples: ["Ročný Finančný Prehľad Za Rok 2026"],
    });
    const pl: StyleText[] = [
      ["sheets[0].title", "Rejestr Sprzedaży Vat Za Październik"],
      ["sheets[1].title", "Rejestr sprzedaży VAT za październik"],
      ["sheets[2].title", "Wyniki oddziału w Krakowie za III kwartał"],
    ];
    const sheetTitles = { isTitle: (p: string) => p.endsWith(".title") };
    expect(proseStats(pl, { lang: "pl-PL", ...sheetTitles })).toMatchObject({
      headlineCase: 1,
      headlineSamples: ["Rejestr Sprzedaży Vat Za Październik"],
    });
  });

  it("leaves Czech and Croatian titles with proper names alone (false positives)", () => {
    const texts: StyleText[] = [
      ["slides[0].title", "Spolupráce s Českou spořitelnou v Praze"],
      ["slides[1].title", "Výsledky pobočky Brno za 3. čtvrtletí"],
      ["slides[2].title", "Ugovor s Hrvatskom narodnom bankom"],
      ["slides[3].title", "Poslovanje u Zagrebu i okolici"],
      ["slides[4].title", "Přehled DPH za rok 2026"],
    ];
    expect(proseStats(texts, { lang: "cs", ...deckPaths }).headlineCase).toBe(0);
    expect(proseStats(texts, { lang: "hr", ...deckPaths }).headlineCase).toBe(0);
    // Known limit (see isHeadlineCase): a title whose only long words are proper names still counts.
    expect(isHeadlineCase("Poslovanje u Zagrebu i Splitu")).toBe(true);
  });

  it("isHeadlineCase: sentence case, numbers, acronyms and short titles are fine", () => {
    expect(isHeadlineCase("Éves pénzügyi összefoglaló")).toBe(false);
    expect(isHeadlineCase("A 2026. évi Pénzügyi Terv")).toBe(false);
    expect(isHeadlineCase("Q3 Bevétel ÁFA")).toBe(false);
    expect(isHeadlineCase("Pénzügyi Terv")).toBe(false);
    expect(isHeadlineCase("A Pénzügyi Terv Céljai")).toBe(true);
  });

  it("counts em dashes and paragraph-long list items, and the rate per 1000 words", () => {
    const long = Array.from({ length: LONG_ITEM_WORDS + 1 }, (_, i) => `szó${i}`).join(" ");
    const texts: StyleText[] = [
      ["slides[1].bullets[0]", long],
      ["slides[1].bullets[1]", "Bevétel — kiadás — eredmény"],
      ["slides[1].takeaway", long],
    ];
    const s = proseStats(texts, { lang: "hu", ...deckPaths });
    expect(s).toMatchObject({ emDashes: 2, longItems: 1 });
    expect(s.per1000).toBe(Math.round((3 / s.words) * 10_000) / 10);
  });
});

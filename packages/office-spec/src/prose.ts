// Default-writing quality counters for generated Office files,
// in our own words. They need no writing style: they count what reads weak in business prose whoever the reader is,
// so a scorecard can say how much filler a deliverable carries per 1 000
// words before and after a prompt change. Deterministic, measurement only:
// nothing here sends a finding to a reviser or costs a model call.

import type { StyleText } from "./style";

/**
 * Built-in filler phrases and stock AI wording, by language code. Each one adds
 * length and no information; a business reader skims past it. Only English
 * ships here; pass `fillerPhrases` to `proseStats` for any other language.
 * Terms of 5+ letters also match with a suffix (inflected languages).
 */
export const FILLER_PHRASES: Readonly<Record<string, readonly string[]>> = {
  en: [
    "it is important to note",
    "it's important to note",
    "it is worth noting",
    "it's worth noting",
    "in conclusion",
    "delve into",
    "seamless",
    "holistic",
    "synergy",
    "in today's fast-paced",
    "game-changer",
    "navigate the complexities",
    "plays a crucial role",
    "plays a pivotal role",
  ],
};

/** A list item or bullet above this many words reads as a paragraph squeezed into a list. */
export const LONG_ITEM_WORDS = 30;

export interface ProseOptions {
  /** BCP 47 tag or language code of the deliverable; picks the built-in filler list and the title-case check. */
  lang: string;
  /**
   * Filler phrases to count instead of the built-in list for `lang`
   * (`FILLER_PHRASES`). Use it for languages without a built-in list.
   */
  fillerPhrases?: readonly string[];
  /** True for a path that holds a title or heading (title case is judged there only). */
  isTitle?: (path: string) => boolean;
  /** True for a path that holds a list item or bullet. */
  isItem?: (path: string) => boolean;
}

export interface ProseStats {
  words: number;
  /** Filler phrase hits, and which phrases (first few). */
  filler: number;
  fillerSamples: string[];
  /** HU/CS/HR/SK/PL titles written in English headline case ("Éves Pénzügyi Összefoglaló"). */
  headlineCase: number;
  headlineSamples: string[];
  emDashes: number;
  /** List items / bullets above LONG_ITEM_WORDS words. */
  longItems: number;
  /** (filler + headline case + em dashes + long items) per 1 000 words, one decimal. */
  per1000: number;
}

const SAMPLES_MAX = 5;
const escapeRegExp = (s: string) => s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");

function phrasePattern(phrase: string): RegExp {
  const tail = phrase.length >= 5 ? "" : "(?!\\p{L})";
  return new RegExp(`(?<!\\p{L})${escapeRegExp(phrase)}${tail}`, "giu");
}

const wordsIn = (text: string) => text.split(/\s+/).filter((w) => /[\p{L}\p{N}]/u.test(w));

/**
 * Languages whose orthography capitalises only the first word of a title (and
 * proper names): Hungarian, Czech, Croatian, Slovak and Polish. English
 * headline case there is a translation tell. Other languages are not judged
 * (German capitalises every noun, English titles may use headline case).
 */
const SENTENCE_CASE_TITLE_LANGS: ReadonlySet<string> = new Set(["hu", "cs", "hr", "sk", "pl"]);

/**
 * Hungarian, Czech, Croatian, Slovak and Polish capitalise only the first word of a title (and proper names).
 * Flagged when the title has 3+ words and every word of 3+ letters after the
 * first starts upper case (all-caps acronyms excluded), with at least two of
 * them. A title whose long words are all proper names ("Magyar Nemzeti Bank",
 * "Poslovanje u Zagrebu i Splitu") is counted too; it is rare in a heading and
 * the number is a measure, not a fix.
 */
export function isHeadlineCase(title: string): boolean {
  const words = wordsIn(title).map((w) => w.replace(/^[^\p{L}]+|[^\p{L}]+$/gu, "")).filter(Boolean);
  if (words.length < 3) return false;
  const rest = words.slice(1).filter((w) => w.length >= 3 && w !== w.toUpperCase());
  return rest.length >= 2 && rest.every((w) => w[0] === w[0].toUpperCase() && w[0] !== w[0].toLowerCase());
}

/** Counts of weak default writing over the visible texts. Pure. */
export function proseStats(texts: readonly StyleText[], options: ProseOptions): ProseStats {
  const lang = options.lang.toLowerCase().split(/[-_]/)[0];
  const patterns = (options.fillerPhrases ?? FILLER_PHRASES[lang] ?? []).map((p) => ({ phrase: p, re: phrasePattern(p) }));
  const stats: ProseStats = {
    words: 0,
    filler: 0,
    fillerSamples: [],
    headlineCase: 0,
    headlineSamples: [],
    emDashes: 0,
    longItems: 0,
    per1000: 0,
  };
  for (const [path, text] of texts) {
    if (!text?.trim()) continue;
    const words = wordsIn(text).length;
    stats.words += words;
    for (const { phrase, re } of patterns) {
      const hits = text.match(re)?.length ?? 0;
      if (!hits) continue;
      stats.filler += hits;
      if (stats.fillerSamples.length < SAMPLES_MAX && !stats.fillerSamples.includes(phrase)) stats.fillerSamples.push(phrase);
    }
    if (SENTENCE_CASE_TITLE_LANGS.has(lang) && options.isTitle?.(path) && isHeadlineCase(text)) {
      stats.headlineCase += 1;
      if (stats.headlineSamples.length < SAMPLES_MAX) stats.headlineSamples.push(text);
    }
    stats.emDashes += text.split("—").length - 1;
    if (options.isItem?.(path) && words > LONG_ITEM_WORDS) stats.longItems += 1;
  }
  const weak = stats.filler + stats.headlineCase + stats.emDashes + stats.longItems;
  stats.per1000 = stats.words ? Math.round((weak / stats.words) * 10_000) / 10 : 0;
  return stats;
}

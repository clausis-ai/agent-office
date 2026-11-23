import { detectLanguage, primaryLang, wordTokens } from "./language";
import type { WritingProfile } from "./profile";
import { round } from "./xml";

// Writing metrics over the visible text of a file, split into headings,
// paragraphs and bullets. Every metric is a count with a documented rule, so
// the same text always gives the same profile:
//
// - Sentences: paragraph text split after . ! ? (and …) followed by a space and
//   an upper-case letter, digit or quote; common abbreviations (e.g., i.e.,
//   Mr., Dr., No., etc.) do not end a sentence. Bullets count as sentences
//   only when they read as one (see `bulletForm`). Words: letter runs.
// - Passive (English): a form of "be" (or "get"), an optional -ly adverb, then
//   a word ending in -ed or -en or an irregular participle from a fixed list.
// - Register (English): per 1 000 words, "we/our/us", "you/your", "I/me/my",
//   contractions ("we'll", "don't"), formal markers (shall, hereby, herein,
//   pursuant, thereof, therefore, furthermore, whereas). Tone = formal when
//   contractions are under 1 and formal markers 2 or more, or contractions are
//   0 and "you" under 2; informal when contractions are 5 or more; else neutral.
// - Heading case: a heading of 3+ words is title case when 70% or more of its
//   words after the first (minor words such as "and", "of" left out) start
//   upper case, sentence case when none do apart from acronyms and words the
//   text also capitalises mid-sentence (names); upper when all letters are
//   upper case. The profile takes a case when 60% of decided headings agree.
// - Bullet form: a sentence when it ends with . ! ? and has 6+ words, or holds
//   a sentence break inside; else a fragment. 70% agreement decides.
// - Terms (English): 1 to 3 word runs without stopwords, numbers, e-mail
//   addresses, links or names (words the text capitalises mid-sentence), seen
//   at least twice; ranked by count times length, top 15.
// - Dates and numbers: fixed patterns, listed in the order first seen.

export interface WritingSample {
  headings: readonly string[];
  paragraphs: readonly string[];
  bullets: readonly string[];
  /** Text only scanned for date and number formats (table cells, sheet cells). */
  other?: readonly string[];
  /** Language tags the file declares on its text, most used first. */
  declaredLangs?: readonly string[];
}

const ABBREVIATIONS = /\b(?:e\.g|i\.e|etc|mr|mrs|ms|dr|prof|no|vs|approx|inc|ltd|co|fig|cf|al|jan|feb|mar|apr|jun|jul|aug|sep|sept|oct|nov|dec|st|nr|bzw|ca|z\.b|u\.a)\.$/i;

/** Sentences of a paragraph (see the file header). */
export function splitSentences(text: string): string[] {
  const clean = text.replace(/\s+/g, " ").trim();
  if (!clean) return [];
  const out: string[] = [];
  let start = 0;
  const re = /[.!?…]+["'”’)]*\s+(?=["'“‘(]?[\p{Lu}\p{N}])/gu;
  for (const m of clean.matchAll(re)) {
    const end = m.index! + m[0].trimEnd().length;
    const piece = clean.slice(start, end);
    if (ABBREVIATIONS.test(piece) || /\b\p{Lu}\.$/u.test(piece)) continue;
    out.push(piece.trim());
    start = m.index! + m[0].length;
  }
  const rest = clean.slice(start).trim();
  if (rest) out.push(rest);
  return out;
}

export const countWords = (text: string) => wordTokens(text).length;

const BE = "(?:am|is|are|was|were|be|been|being|get|gets|got|gotten)";
const IRREGULAR =
  "(?:made|done|given|taken|seen|known|shown|written|sent|held|kept|paid|sold|told|found|built|brought|bought|thought|left|set|put|cut|run|led|met|read|spent|won|lost|chosen|drawn|driven|grown|hidden|spoken|broken|frozen|stolen|worn|torn|understood|begun|become|forgotten|meant|felt|heard|laid|lent|said|split|spread|hit|let|shut|sought|taught|caught|fed|fought)";
const PASSIVE = new RegExp(`\\b${BE}\\s+(?:\\w+ly\\s+)?(?:\\w{2,}(?:ed|en)|${IRREGULAR})\\b`, "i");

/** True when an English sentence holds a passive construction. */
export const isPassive = (sentence: string) => PASSIVE.test(sentence);

const MINOR = new Set(["a", "an", "the", "and", "or", "but", "nor", "of", "in", "on", "at", "to", "for", "by", "with", "from", "as", "per", "via", "vs", "into", "over"]);

/** "title", "sentence", "upper", or null when the heading cannot say (short, numbers only). */
export function headingCase(heading: string, names: ReadonlySet<string> = new Set()): "title" | "sentence" | "upper" | null {
  const text = stripHeadingNumber(heading);
  const words = text.match(/\p{L}[\p{L}\p{M}'’-]*/gu) ?? [];
  if (words.length < 3) return null;
  const letters = words.join("");
  if (letters.length >= 4 && letters === letters.toUpperCase() && letters !== letters.toLowerCase()) return "upper";
  const rest = words.slice(1).filter((w) => !MINOR.has(w.toLowerCase()));
  if (rest.length === 0) return null;
  const isAcronym = (w: string) => w.length > 1 && w === w.toUpperCase();
  const upper = rest.filter((w) => /^\p{Lu}/u.test(w) && !isAcronym(w));
  if (upper.length >= Math.ceil(rest.length * 0.7) && upper.length >= 2) return "title";
  if (upper.every((w) => names.has(w.toLowerCase()))) return "sentence";
  return null;
}

/** The heading's number prefix kind ("1.", "1.2", "IV.", "B)"), or "none". */
export function headingNumbering(heading: string): WritingProfile["headings"]["numbering"] {
  const t = heading.trim();
  if (/^\d+(?:\.\d+)+\.?\s/.test(t)) return "outline";
  if (/^\d+[.)]?\s/.test(t)) return "decimal";
  if (/^(?=[IVXLC]+[.)]\s)[IVXLC]+[.)]\s/.test(t)) return "roman";
  if (/^[A-Z][.)]\s/.test(t)) return "letter";
  return "none";
}

export const stripHeadingNumber = (heading: string) => heading.trim().replace(/^(?:\d+(?:\.\d+)*\.?|[IVXLC]+[.)]|[A-Z][.)])\s+/, "");

/** "sentence" or "fragment" (see the file header). */
export function bulletForm(bullet: string): "sentence" | "fragment" {
  const t = bullet.trim();
  if (splitSentences(t).length > 1) return "sentence";
  return /[.!?]["'”’)]*$/.test(t) && countWords(t) >= 6 ? "sentence" : "fragment";
}

export function bulletEnd(bullet: string): "period" | "semicolon" | "none" {
  const t = bullet.trim().replace(/["'”’)]+$/, "");
  if (/[.!?]$/.test(t)) return "period";
  if (/[;,]$/.test(t)) return "semicolon";
  return "none";
}

const CONTRACTION = /\b\p{L}+'(?:s|re|ve|ll|d|m|t)\b/giu;
const FORMAL = /\b(?:shall|hereby|herein|hereto|pursuant|thereof|therein|therefore|furthermore|whereas|notwithstanding|aforementioned)\b/gi;

export interface RegisterCounts {
  we: number;
  you: number;
  i: number;
  contractions: number;
  formalMarkers: number;
}

/** Raw counts (not per 1 000 words) of register markers in English text. */
export function registerCounts(text: string): RegisterCounts {
  const t = text.replace(/[’]/g, "'");
  const count = (re: RegExp) => (t.match(re) ?? []).length;
  return {
    we: count(/\b(?:we|our|ours|us)\b/gi),
    you: count(/\b(?:you|your|yours)\b/gi),
    i: count(/\b(?:I|me|my|mine)\b/g),
    // "it's", "let's", "don't" ... but not a possessive "company's": only common pronoun and auxiliary stems count.
    contractions: (t.match(CONTRACTION) ?? []).filter((c) => /^(?:i|you|we|they|he|she|it|that|there|here|what|who|let|don|doesn|didn|isn|aren|wasn|weren|won|wouldn|can|couldn|shouldn|haven|hasn|hadn|mustn)'/i.test(c)).length,
    formalMarkers: count(FORMAL),
  };
}

export function tone(per1000: RegisterCounts): "formal" | "neutral" | "informal" {
  if (per1000.contractions >= 5) return "informal";
  if ((per1000.contractions < 1 && per1000.formalMarkers >= 2) || (per1000.contractions === 0 && per1000.you < 2)) return "formal";
  return "neutral";
}

const EN_STOP = new Set(
  "a an the and or but nor of in on at to for by with from as per via into over under about above after before between during through without within is are was were be been being am do does did done have has had having will would shall should can could may might must not no yes this that these those it its they them their there here we our us you your i me my he she his her who whom which what when where why how all any each every some such than then so too very also only just more most less least other another same both either neither if else while because since until unless though although whether one two three new next use used using make made per".split(
    " ",
  ),
);

/** Words the text capitalises mid-sentence at least half the time: treated as names. */
export function nameWords(sentences: readonly string[]): Set<string> {
  const upper = new Map<string, number>();
  const total = new Map<string, number>();
  for (const s of sentences) {
    const words = s.match(/\p{L}[\p{L}\p{M}'’-]*/gu) ?? [];
    words.forEach((w, i) => {
      const key = w.toLowerCase();
      if (i === 0) return;
      total.set(key, (total.get(key) ?? 0) + 1);
      if (/^\p{Lu}/u.test(w)) upper.set(key, (upper.get(key) ?? 0) + 1);
    });
  }
  const out = new Set<string>();
  for (const [k, n] of upper) if (n * 2 >= (total.get(k) ?? 0)) out.add(k);
  return out;
}

/** Frequent terms and phrases of English text (see the file header). */
export function topTerms(texts: readonly string[], names: ReadonlySet<string>, limit = 15): { term: string; count: number }[] {
  const counts = new Map<string, number>();
  for (const raw of texts) {
    const text = raw
      .replace(/\S+@\S+\.\S+/g, " | ")
      .replace(/\bhttps?:\/\/\S+|\bwww\.\S+/gi, " | ")
      .replace(/[.!?;:,()[\]"“”]/g, " | ");
    for (const chunk of text.split("|")) {
      const words = chunk.match(/[\p{L}\p{N}][\p{L}\p{N}'’-]*/gu) ?? [];
      const ok = words.map((w) => {
        const k = w.toLowerCase().replace(/[’]/g, "'");
        return /\p{N}/u.test(k) || k.length < 3 || EN_STOP.has(k) || names.has(k) || k.includes("'") ? null : k;
      });
      for (let i = 0; i < ok.length; i++) {
        for (let n = 1; n <= 3 && i + n <= ok.length; n++) {
          const run = ok.slice(i, i + n);
          if (run.some((w) => w === null)) break;
          const key = run.join(" ");
          counts.set(key, (counts.get(key) ?? 0) + 1);
        }
      }
    }
  }
  const rows = [...counts].filter(([, c]) => c >= 2).map(([term, count]) => ({ term, count, score: count * term.split(" ").length }));
  // A phrase seen as often as its parts makes the parts redundant.
  const kept = rows.filter((r) => !rows.some((o) => o !== r && o.count >= r.count && o.term.length > r.term.length && ` ${o.term} `.includes(` ${r.term} `)));
  return kept
    .sort((a, b) => b.score - a.score || b.count - a.count || a.term.localeCompare(b.term))
    .slice(0, limit)
    .map(({ term, count }) => ({ term, count }));
}

const MONTHS = "(?:jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)";
const DATE_PATTERNS: [string, RegExp][] = [
  ["YYYY-MM-DD", /\b\d{4}-\d{2}-\d{2}\b/],
  ["DD.MM.YYYY", /\b\d{1,2}\.\s?\d{1,2}\.\s?\d{4}\b/],
  ["YYYY. MM. DD.", /\b\d{4}\.\s?\d{1,2}\.\s?\d{1,2}\./],
  ["DD/MM/YYYY or MM/DD/YYYY", /\b\d{1,2}\/\d{1,2}\/\d{2,4}\b/],
  ["D Month YYYY", new RegExp(`\\b\\d{1,2}(?:st|nd|rd|th)?\\s+${MONTHS}\\.?\\s+\\d{4}\\b`, "i")],
  ["Month D, YYYY", new RegExp(`\\b${MONTHS}\\.?\\s+\\d{1,2}(?:st|nd|rd|th)?,\\s+\\d{4}\\b`, "i")],
  ["Month YYYY", new RegExp(`\\b${MONTHS}\\s+\\d{4}\\b`, "i")],
];
const NUMBER_PATTERNS: [string, RegExp][] = [
  ["1,234.5", /\b\d{1,3}(?:,\d{3})+(?:\.\d+)?\b/],
  ["1.234,5", /\b\d{1,3}(?:\.\d{3})+,\d+\b/],
  ["1 234,5", /\b\d{1,3}(?:[  ]\d{3})+(?:,\d+)?\b/],
  ["1234.5", /(?<![\d,.])\d{4,}\.\d+\b/],
  ["0,5 (decimal comma)", /(?<![\d.])\d+,\d{1,2}(?![\d])/],
  ["12%", /\d%/],
  ["12 %", /\d[  ]%/],
];

/** Labels of the date and number patterns found, in first-seen order. */
export function formatsSeen(texts: readonly string[]): { dates: string[]; numbers: string[] } {
  const all = texts.join("\n");
  const pick = (patterns: [string, RegExp][]) =>
    patterns
      .map(([label, re]) => ({ label, at: all.search(re) }))
      .filter((p) => p.at >= 0)
      .sort((a, b) => a.at - b.at)
      .map((p) => p.label);
  const dates = pick(DATE_PATTERNS);
  // "D Month YYYY" also matches "Month YYYY"; keep the longer form only.
  const filtered = dates.includes("D Month YYYY") || dates.includes("Month D, YYYY") ? dates.filter((d) => d !== "Month YYYY") : dates;
  return { dates: filtered, numbers: pick(NUMBER_PATTERNS) };
}

function quantile(sorted: readonly number[], q: number): number {
  if (sorted.length === 0) return 0;
  const at = Math.min(sorted.length - 1, Math.max(0, Math.ceil(q * sorted.length) - 1));
  return sorted[at]!;
}

function majority<T extends string>(values: readonly T[], share: number): T | "mixed" | null {
  if (values.length === 0) return null;
  const counts = new Map<T, number>();
  for (const v of values) counts.set(v, (counts.get(v) ?? 0) + 1);
  const [top, n] = [...counts].sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0]))[0]!;
  return n >= values.length * share ? top : "mixed";
}

/** The writing half of a StyleProfile. */
export function analyzeWriting(sample: WritingSample): WritingProfile {
  const prose = sample.paragraphs.filter((p) => countWords(p) >= 3);
  const sentenceBullets = sample.bullets.filter((b) => bulletForm(b) === "sentence");
  const sentences = [...prose, ...sentenceBullets].flatMap(splitSentences).filter((s) => countWords(s) >= 2);
  const allText = [...sample.headings, ...sample.paragraphs, ...sample.bullets].join("\n");
  const words = countWords(allText);

  const declared = sample.declaredLangs?.[0] ?? null;
  const detected = detectLanguage(allText);
  const lang = detected && primaryLang(declared) !== detected ? detected : declared ?? detected ?? "und";
  const english = primaryLang(lang) === "en";

  const lengths = sentences.map(countWords).sort((a, b) => a - b);
  const sentenceWords =
    lengths.length > 0
      ? { mean: round(lengths.reduce((a, b) => a + b, 0) / lengths.length), median: quantile(lengths, 0.5), p90: quantile(lengths, 0.9) }
      : null;

  let register: WritingProfile["register"] = null;
  let passiveShare: number | null = null;
  let terms: WritingProfile["terms"] = null;
  const names = nameWords(sentences);
  if (english && words >= 80) {
    const raw = registerCounts([...sample.paragraphs, ...sample.bullets].join("\n"));
    const per = (n: number) => round((n * 1000) / words);
    const per1000 = { we: per(raw.we), you: per(raw.you), i: per(raw.i), contractions: per(raw.contractions), formalMarkers: per(raw.formalMarkers) };
    register = { ...per1000, tone: tone(per1000) };
    passiveShare = sentences.length > 0 ? round(sentences.filter(isPassive).length / sentences.length, 2) : null;
    terms = topTerms([...sample.headings, ...sample.paragraphs, ...sample.bullets], names);
  }

  const cases = sample.headings.map((h) => headingCase(h, names)).filter((c): c is "title" | "sentence" | "upper" => c !== null);
  const numbering = sample.headings.map(headingNumbering);
  const numbered = numbering.filter((n) => n !== "none");
  const headingNumberingKind = numbered.length >= Math.max(1, sample.headings.length * 0.5) ? (majority(numbered, 0.5) as WritingProfile["headings"]["numbering"]) : "none";

  const bulletForms = sample.bullets.map(bulletForm);
  const ends = sample.bullets.map(bulletEnd);
  const bulletWords = sample.bullets.map(countWords);

  const formats = formatsSeen([...sample.paragraphs, ...sample.bullets, ...sample.headings, ...(sample.other ?? [])]);
  return {
    lang,
    declaredLang: declared,
    detectedLang: detected,
    englishHeuristics: english,
    words,
    sentences: sentences.length,
    sentenceWords,
    passiveShare,
    register,
    headings: {
      count: sample.headings.length,
      case: (majority(cases, 0.6) ?? null) as WritingProfile["headings"]["case"],
      numbering: headingNumberingKind === ("mixed" as string) ? "decimal" : headingNumberingKind,
      endPunctuation: sample.headings.length > 0 && sample.headings.filter((h) => /[.:]$/.test(h.trim())).length > sample.headings.length / 2,
    },
    bullets: {
      count: sample.bullets.length,
      form: majority(bulletForms, 0.7),
      endPunctuation: majority(ends, 0.7),
      meanWords: bulletWords.length ? round(bulletWords.reduce((a, b) => a + b, 0) / bulletWords.length) : null,
    },
    terms,
    dateFormats: formats.dates,
    numberFormats: formats.numbers,
    avoid: [],
  };
}

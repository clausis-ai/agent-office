import type { StyleProfile } from "./profile";
import {
  bulletEnd,
  bulletForm,
  countWords,
  headingCase,
  headingNumbering,
  isPassive,
  nameWords,
  registerCounts,
  splitSentences,
} from "./writing";
import { primaryLang } from "./language";

// checkWritingStyle: new text against a StyleProfile's writing half. Rules
// Y1..Y8, deterministic, each one a finding with the path of the text:
//
// Y1 sentence length: the text's mean is over 1.3 x the profile mean + 2
//    words, or one sentence is over max(1.25 x the profile's 90th percentile, 20).
// Y2 heading case differs from the profile's (sentence / title / upper).
// Y3 heading numbering: the profile numbers headings and the text does not, or the reverse.
// Y4 bullet form: fragments where the profile writes sentences, or the reverse.
// Y5 bullet end punctuation differs (full stop vs none).
// Y6 register (English profiles): contractions where the profile has none,
//    "I" where the profile never uses it, "you" where the profile never does.
// Y7 passive voice (English): the share is over the profile's + 0.25 while
//    the profile is mostly active.
// Y8 avoided terms: the profile's `avoid` list plus `opts.avoid`.
//
// A rule only runs when the profile has enough evidence for it (5+ sentences
// for Y1 and Y7, 3+ bullets for Y4 and Y5, a decided heading case for Y2).

export interface WritingText {
  /** Where the text lives, e.g. `blocks[3]` or `slides[2].bullets[1]`. */
  path: string;
  text: string;
  role: "heading" | "paragraph" | "bullet";
}

export interface WritingFinding {
  rule: "Y1" | "Y2" | "Y3" | "Y4" | "Y5" | "Y6" | "Y7" | "Y8";
  severity: "warning";
  path: string;
  message: string;
}

export interface CheckWritingOptions {
  /** Extra terms the text must not use (added to the profile's `avoid`). */
  avoid?: readonly string[];
  /** Most findings returned. Default 20. */
  max?: number;
}

/** Plain text as checkable pieces: `# ` lines are headings, `- `, `* `, `• ` lines bullets, other lines paragraphs. */
export function textPieces(text: string): WritingText[] {
  return text
    .split(/\r?\n/)
    .map((line, i) => ({ line: line.trim(), i }))
    .filter(({ line }) => line.length > 0)
    .map(({ line, i }) => {
      if (/^#{1,6}\s/.test(line)) return { path: `line ${i + 1}`, text: line.replace(/^#+\s+/, ""), role: "heading" as const };
      if (/^[-*•]\s/.test(line)) return { path: `line ${i + 1}`, text: line.replace(/^[-*•]\s+/, ""), role: "bullet" as const };
      return { path: `line ${i + 1}`, text: line, role: "paragraph" as const };
    });
}

const quote = (s: string, n = 60) => (s.length > n ? `"${s.slice(0, n - 3)}..."` : `"${s}"`);

export function checkWritingStyle(input: string | readonly WritingText[], profile: StyleProfile, opts: CheckWritingOptions = {}): WritingFinding[] {
  const pieces = typeof input === "string" ? textPieces(input) : input;
  const w = profile.writing;
  const out: WritingFinding[] = [];
  const add = (rule: WritingFinding["rule"], path: string, message: string) => out.push({ rule, severity: "warning", path, message });

  const headings = pieces.filter((p) => p.role === "heading");
  const bullets = pieces.filter((p) => p.role === "bullet");
  const prose = pieces.filter((p) => p.role === "paragraph" || (p.role === "bullet" && bulletForm(p.text) === "sentence"));
  const sentences = prose.flatMap((p) => splitSentences(p.text).filter((s) => countWords(s) >= 2).map((s) => ({ path: p.path, s })));
  const names = nameWords(sentences.map((x) => x.s));

  // Y1
  if (w.sentenceWords && w.sentences >= 5 && sentences.length > 0) {
    const limit = Math.max(Math.ceil(w.sentenceWords.p90 * 1.25), 20);
    for (const { path, s } of sentences) {
      const n = countWords(s);
      if (n > limit) add("Y1", path, `Sentence of ${n} words; this style keeps them under ${limit} (median ${w.sentenceWords.median}). Split it: ${quote(s)}`);
    }
    const mean = sentences.reduce((a, x) => a + countWords(x.s), 0) / sentences.length;
    if (sentences.length >= 3 && mean > w.sentenceWords.mean * 1.3 + 2) {
      add("Y1", "text", `Sentences average ${Math.round(mean)} words; this style averages ${Math.round(w.sentenceWords.mean)}. Write shorter sentences.`);
    }
  }

  // Y2
  const wantCase = w.headings.case;
  if (wantCase && wantCase !== "mixed") {
    for (const h of headings) {
      const got = headingCase(h.text, names);
      if (got && got !== wantCase) add("Y2", h.path, `Heading in ${got} case; this style uses ${wantCase} case: ${quote(h.text)}`);
    }
  }

  // Y3
  if (headings.length >= 2) {
    const numbered = headings.filter((h) => headingNumbering(h.text) !== "none").length;
    if (w.headings.numbering !== "none" && numbered === 0) add("Y3", headings[0]!.path, `This style numbers its headings (${w.headings.numbering}); these headings have no numbers.`);
    if (w.headings.numbering === "none" && w.headings.count >= 2 && numbered > headings.length / 2) add("Y3", headings[0]!.path, "This style does not number its headings; drop the numbers.");
  }

  // Y4, Y5
  if (w.bullets.count >= 3) {
    const form = w.bullets.form;
    const end = w.bullets.endPunctuation;
    for (const b of bullets) {
      const f = bulletForm(b.text);
      if ((form === "fragment" || form === "sentence") && f !== form) {
        add("Y4", b.path, form === "fragment" ? `Bullet is a full sentence; this style uses short fragments: ${quote(b.text)}` : `Bullet is a fragment; this style writes bullets as full sentences: ${quote(b.text)}`);
        continue;
      }
      const e = bulletEnd(b.text);
      if (end === "none" && e === "period") add("Y5", b.path, `Bullet ends with a full stop; this style has no end punctuation in bullets: ${quote(b.text)}`);
      if (end === "period" && e === "none") add("Y5", b.path, `Bullet has no full stop; this style ends bullets with one: ${quote(b.text)}`);
    }
  }

  // Y6, Y7: English heuristics only.
  if (w.englishHeuristics && w.register && primaryLang(w.lang) === "en") {
    const r = w.register;
    let youTotal = 0;
    const youPaths: string[] = [];
    for (const p of pieces) {
      const c = registerCounts(p.text);
      if (r.contractions < 1 && c.contractions > 0) add("Y6", p.path, `Contraction in a style that writes none (write "do not", "we will"): ${quote(p.text)}`);
      if (r.i < 0.5 && c.i > 0) add("Y6", p.path, `"I" in a style that never uses it; write as "we" or name the team: ${quote(p.text)}`);
      if (c.you > 0) {
        youTotal += c.you;
        youPaths.push(p.path);
      }
    }
    if (r.you === 0 && youTotal >= 2) add("Y6", youPaths[0]!, `This style never addresses the reader as "you"; the text does ${youTotal} times.`);
    if (w.passiveShare !== null && w.sentences >= 5 && w.passiveShare <= 0.2 && sentences.length >= 4) {
      const passive = sentences.filter((x) => isPassive(x.s));
      const share = passive.length / sentences.length;
      if (share > w.passiveShare + 0.25) add("Y7", passive[0]!.path, `${Math.round(share * 100)}% of sentences are passive; this style is mostly active (${Math.round(w.passiveShare * 100)}%). Say who does what: ${quote(passive[0]!.s)}`);
    }
  }

  // Y8
  const avoid = [...new Set([...w.avoid, ...(opts.avoid ?? [])].map((t) => t.trim()).filter(Boolean))];
  if (avoid.length) {
    for (const p of pieces) {
      for (const term of avoid) {
        const re = new RegExp(`(?<![\\p{L}\\p{N}])${term.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}(?![\\p{L}\\p{N}])`, "iu");
        if (re.test(p.text)) add("Y8", p.path, `Uses "${term}", which this style avoids.`);
      }
    }
  }

  return out.slice(0, opts.max ?? 20);
}

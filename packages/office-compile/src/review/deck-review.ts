import { type Bullet, checkStyle, type DeckSpec, type SlideSpec, type SpecIssue, type StyleTarget, type StyleText } from "@vatsonai/office-spec";
import { contrastRatio } from "../pptx/layout";

// Machine half of the deck look-and-fix loop. Every finding is
// keyed by a design-rule id from `DESIGN_RULES` (D1..D9) so the reviser, the
// vision reviewer and the scorecard speak one vocabulary. Sources: the spec
// checks and compiler layout findings (re-keyed here), plus deck-level checks
// that need the whole spec (placeholders, rhythm, structure, palette).

export type FindingSource = "spec" | "compile" | "render" | "machine" | "vision";

export interface ReviewFinding {
  /** Design rule id (D1..D9, W1..W9, P1..P3). */
  rule: string;
  /** Dotted spec path, `(deck)` for deck-wide findings. */
  path: string;
  severity: "error" | "warning";
  message: string;
  source: FindingSource;
  /** False when a spec edit cannot fix it (renderer/engine problem): reported, never sent to the reviser. */
  fixable: boolean;
}

const bulletText = (b: Bullet) => (typeof b === "string" ? b : b.text);

/** Every visible string of a slide with its spec path. */
function slideTexts(slide: SlideSpec, sp: string): [string, string][] {
  const out: [string, string][] = [[`${sp}.title`, slide.title]];
  const bullets = (path: string, list: readonly Bullet[] | undefined) =>
    list?.forEach((b, i) => out.push([`${path}[${i}]`, bulletText(b)]));
  switch (slide.kind) {
    case "title":
    case "section":
      if (slide.subtitle) out.push([`${sp}.subtitle`, slide.subtitle]);
      break;
    case "closing":
      if (slide.subtitle) out.push([`${sp}.subtitle`, slide.subtitle]);
      if (slide.contact) out.push([`${sp}.contact`, slide.contact]);
      break;
    case "bullets":
      bullets(`${sp}.bullets`, slide.bullets);
      break;
    case "twoColumn":
      if (slide.left.heading) out.push([`${sp}.left.heading`, slide.left.heading]);
      if (slide.right.heading) out.push([`${sp}.right.heading`, slide.right.heading]);
      bullets(`${sp}.left.bullets`, slide.left.bullets);
      bullets(`${sp}.right.bullets`, slide.right.bullets);
      break;
    case "table":
      slide.columns.forEach((c, i) => out.push([`${sp}.columns[${i}]`, c]));
      slide.rows.forEach((r, ri) =>
        r.forEach((cell, ci) => typeof cell === "string" && out.push([`${sp}.rows[${ri}][${ci}]`, cell])),
      );
      break;
    case "chart":
      if (slide.takeaway) out.push([`${sp}.takeaway`, slide.takeaway]);
      break;
    case "stat":
      slide.stats.forEach((s, i) => {
        out.push([`${sp}.stats[${i}].value`, s.value]);
        out.push([`${sp}.stats[${i}].caption`, s.caption]);
      });
      break;
    case "imageText":
      if (slide.body) out.push([`${sp}.body`, slide.body]);
      bullets(`${sp}.bullets`, slide.bullets);
      break;
    case "timeline":
      slide.steps.forEach((s, i) => {
        out.push([`${sp}.steps[${i}].title`, s.title]);
        if (s.body) out.push([`${sp}.steps[${i}].body`, s.body]);
      });
      break;
    case "cards":
      slide.cards.forEach((card, i) => {
        out.push([`${sp}.cards[${i}].title`, card.title]);
        if (card.body) out.push([`${sp}.cards[${i}].body`, card.body]);
        card.fields?.forEach((f, k) => out.push([`${sp}.cards[${i}].fields[${k}].value`, f.value]));
      });
      break;
    case "decision":
      out.push([`${sp}.ask`, slide.ask]);
      slide.fields.forEach((f, k) => out.push([`${sp}.fields[${k}].value`, f.value]));
      break;
    case "quote":
      out.push([`${sp}.quote`, slide.quote]);
      if (slide.attribution) out.push([`${sp}.attribution`, slide.attribution]);
      if (slide.role) out.push([`${sp}.role`, slide.role]);
      break;
    case "agenda":
      slide.items.forEach((it, i) => {
        if (typeof it === "string") out.push([`${sp}.items[${i}]`, it]);
        else {
          out.push([`${sp}.items[${i}].title`, it.title]);
          if (it.detail) out.push([`${sp}.items[${i}].detail`, it.detail]);
        }
      });
      break;
    case "comparison":
      slide.options.forEach((o, i) => out.push([`${sp}.options[${i}]`, o]));
      slide.rows.forEach((r, ri) => {
        out.push([`${sp}.rows[${ri}].criterion`, r.criterion]);
        r.values.forEach((v, vi) => typeof v === "string" && out.push([`${sp}.rows[${ri}].values[${vi}]`, v]));
      });
      break;
    case "kpis":
      slide.items.forEach((k, i) => {
        out.push([`${sp}.items[${i}].value`, k.value]);
        out.push([`${sp}.items[${i}].label`, k.label]);
      });
      break;
  }
  if (slide.notes) out.push([`${sp}.notes`, slide.notes]);
  return out;
}

/** Every text a reader or presenter sees in the deck, with its spec path. */
export function deckTexts(spec: DeckSpec): StyleText[] {
  const out: StyleText[] = [["title", spec.title]];
  if (spec.footer) out.push(["footer", spec.footer]);
  spec.slides.forEach((slide, i) => out.push(...slideTexts(slide, `slides[${i}]`)));
  return out;
}

/**
 * Writing-style findings (S1..S4) on the given texts. No target
 * (no active style) = none, so a deck without a style is reviewed as before.
 */
export function styleFindings(texts: readonly StyleText[], target: StyleTarget | null | undefined): ReviewFinding[] {
  if (!target) return [];
  return checkStyle(texts, target).map((i) => ({ ...i, severity: "warning" as const, source: "machine" as const, fixable: true }));
}

/**
 * Fill-in markers a finished deck never shows. Roman numerals ("XX. század",
 * "III. negyedév") are real text, so only XXX+ counts as a placeholder.
 */
const PLACEHOLDER_PATTERNS: readonly RegExp[] = [
  /\blorem ipsum\b/i,
  /\b(?:TBD|TBC|TODO|FIXME)\b/,
  /\bX{3,}\b/,
  /\{\{[^}]*\}\}/,
  /\[[^\]\n]{1,60}\]/,
  /<[^<>\n]{1,40}>/,
  /\b(?:kitöltendő|ide jön|helyőrző|placeholder)\b/i,
];

/** "Thank you" closings in the supported languages; a closing that only thanks has no ask. */
const THANKS = /^(?:köszön|thank|děkuj|ďakuj|dziękuj|danke|vielen dank|hvala|mulțumesc|multumesc|благодар|хвала)/i;

/** A bullet that carries a measured figure (12%, $4 million, 4,2 millió Ft, 1 200 €). */
const FIGURE =
  /[$£]\s?\d|\d[\d\s.,]*\s?(?:%|usd\b|gbp\b|million\b|billion\b|bn\b|k\b|ft\b|huf\b|eur\b|€|kč|czk|zł|pln|lei|ron|millió|milliárd|mrd|m\b|ezer|e\b|db\b)/i;

/** Maps a spec warning or compiler finding to the design rule it breaks. */
export function ruleForIssue(issue: SpecIssue): { rule: string; fixable: boolean } {
  const { path, message: m } = issue;
  if (/^Rendered \d+ pages/.test(m)) return { rule: "D3", fixable: false };
  if (path.startsWith("theme.colors")) return { rule: "D4", fixable: true };
  if (path.endsWith(".image.src")) return { rule: "D8", fixable: true };
  if (/opens with a title slide/.test(m)) return { rule: "D6", fixable: true };
  if (/\.rows$|\.columns$/.test(path) && /rows|columns/.test(m) && !/does not fit/.test(m)) return { rule: "D7", fixable: true };
  if (/^Title has \d+ characters/.test(m)) return { rule: "D1", fixable: true };
  if (/chart shows one series|cannot show negative/.test(m)) return { rule: "D5", fixable: true };
  return { rule: "D3", fixable: true };
}

/** Re-keys spec warnings and compiler findings by rule id. */
export function findingsFromIssues(issues: readonly SpecIssue[], source: "spec" | "compile"): ReviewFinding[] {
  return issues.map((issue) => {
    const { rule, fixable } = ruleForIssue(issue);
    const src = /^Rendered \d+ pages/.test(issue.message) ? "render" : source;
    return { rule, path: issue.path, severity: issue.severity, message: issue.message, source: src, fixable };
  });
}

/** Deck-wide machine checks that need the whole spec. Pure, no rendering. */
export interface ReviewDeckOptions {
  /** The theme came from a template: its colours are not the model's to change, so D4 is left out. */
  template?: boolean;
}

export function reviewDeckSpec(spec: DeckSpec, opts: ReviewDeckOptions = {}): ReviewFinding[] {
  const out: ReviewFinding[] = [];
  const warn = (rule: string, path: string, message: string) =>
    out.push({ rule, path, severity: "warning", message, source: "machine", fixable: true });

  // D8: placeholder text anywhere a reader (or the presenter) sees it.
  spec.slides.forEach((slide, i) => {
    for (const [path, text] of slideTexts(slide, `slides[${i}]`)) {
      const hit = PLACEHOLDER_PATTERNS.map((re) => re.exec(text)?.[0]).find(Boolean);
      if (hit) warn("D8", path, `Placeholder text "${hit}"; write the real content or drop it`);
    }
  });

  // D2: rhythm. Three bullet slides in a row, or a deck that is mostly bullets.
  let run = 0;
  spec.slides.forEach((slide, i) => {
    run = slide.kind === "bullets" ? run + 1 : 0;
    if (run === 3) warn("D2", `slides[${i}]`, "Third bullet slide in a row; turn one into a chart, stat, timeline, table or two columns");
  });
  const content = spec.slides.filter((s) => !["title", "section", "closing"].includes(s.kind));
  const bulletShare = content.filter((s) => s.kind === "bullets").length / Math.max(1, content.length);
  if (content.length >= 4 && bulletShare > 0.6) {
    warn("D2", "(deck)", `${Math.round(bulletShare * 100)}% of content slides are plain bullets; turn some into chart, stat, timeline, table or two-column slides`);
  }

  // D5: figures described in bullets instead of charted.
  spec.slides.forEach((slide, i) => {
    if (slide.kind !== "bullets") return;
    const figures = slide.bullets.filter((b) => FIGURE.test(bulletText(b))).length;
    if (figures >= 3) warn("D5", `slides[${i}]`, `${figures} bullets carry figures; show them as a chart or stat slide`);
  });

  // D6: structure. Sections in long decks, a close that asks for something.
  if (spec.slides.length > 10 && !spec.slides.some((s) => s.kind === "section")) {
    warn("D6", "(deck)", `${spec.slides.length} slides and no section slide; group them under section slides`);
  }
  const last = spec.slides.at(-1);
  const lastPath = `slides[${spec.slides.length - 1}]`;
  if (spec.slides.length >= 4 && last) {
    if (last.kind === "closing" && THANKS.test(last.title.trim()) && !last.subtitle) {
      warn("D6", `${lastPath}.title`, "The deck closes on a thank-you; close with the next steps or the ask (title + subtitle)");
    } else if (!["closing", "bullets", "timeline", "twoColumn"].includes(last.kind)) {
      warn("D6", lastPath, "The deck ends without a close; add next steps or the ask");
    }
  }

  // D4: the accents carry charts and rules; they must stand out from the paper.
  if (opts.template) return out;
  const c = spec.theme.colors;
  for (const key of ["accent", "accent2"] as const) {
    const ratio = contrastRatio(c[key], c.paper);
    if (ratio < 3) {
      warn("D4", `theme.colors.${key}`, `${key} ${c[key]} on paper ${c.paper} has contrast ${ratio.toFixed(1)}:1; charts and highlights need at least 3:1`);
    }
  }
  const muted = contrastRatio(c.muted, c.paper);
  if (muted < 3) warn("D4", "theme.colors.muted", `muted ${c.muted} on paper ${c.paper} has contrast ${muted.toFixed(1)}:1; captions need at least 3:1`);

  return out;
}

/** One line per finding, grouped so the reviser sees the rule it is fixing. */
export function formatFindings(findings: readonly ReviewFinding[]): string {
  return findings
    .map((f) => `${f.severity === "error" ? "ERROR" : "WARN"} [${f.rule}] ${f.path}: ${f.message}`)
    .join("\n");
}

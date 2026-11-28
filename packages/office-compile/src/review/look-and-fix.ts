import { type DeckSpec, formatIssues, reviewChecklist, rulesFor, type StyleTarget } from "@vatsonai/office-spec";
import { buildDeck, type BuildDeckOptions, type BuildDeckResult } from "../pptx/build";
import { deckTexts, findingsFromIssues, formatFindings, type ReviewFinding, reviewDeckSpec, styleFindings } from "./deck-review";

// The deck look-and-fix loop: build -> machine findings (+ an
// optional vision review of the rendered slides) -> the reviser turns the
// findings into an edited spec -> rebuild, at most `maxRounds` times. The
// model calls are injected, so the loop itself is offline and testable; with
// no vision reviewer (unconfigured, or no LibreOffice on the host) it runs on
// machine checks alone. A revision that does not parse or scores worse is
// dropped and the best build so far is returned.

export interface ReviseInput<S> {
  spec: S;
  findings: ReviewFinding[];
  /** `formatFindings(findings)`: the lines a model prompt quotes. */
  feedback: string;
  round: number;
}
export type DeckReviseInput = ReviseInput<DeckSpec>;
/** Returns the edited spec (unparsed model output is fine; the loop validates it). */
export type DeckReviser = (input: DeckReviseInput) => Promise<unknown>;
/** What a vision reviewer returns: findings keyed by the checklist's rule ids. */
export type VisionFinding = Omit<ReviewFinding, "source" | "fixable">;

export interface DeckVisionInput {
  /** One PNG per slide, in order. */
  slides: Uint8Array[];
  spec: DeckSpec;
  /** `reviewChecklist("deck")`: the fixed rubric, one rule per line. */
  checklist: string;
  round: number;
}
/** Returns findings keyed by the checklist's rule ids; anything else is discarded. */
export type DeckVisionReviewer = (input: DeckVisionInput) => Promise<VisionFinding[]>;

export interface LookAndFixDeckOptions extends BuildDeckOptions {
  revise?: DeckReviser;
  vision?: DeckVisionReviewer;
  /** Revision rounds after the first build. Default 2, capped at 2. */
  maxRounds?: number;
  /** Vision findings kept per round. Default 12. */
  maxVisionFindings?: number;
  /** The active writing style's checkable targets (S1..S4). Unset = no style findings. */
  style?: StyleTarget | null;
}

export interface LookAndFixRound {
  round: number;
  /** Findings on this round's build (round 0 = the first build). */
  findings: ReviewFinding[];
  score: number;
  /** What the reviser changed to produce this round; empty on round 0. */
  changes: string[];
  /** Why this round's revision was dropped, if it was. */
  rejected?: string;
  visionError?: string;
  ms: number;
}

export interface LookAndFixDeckResult {
  /** The best build seen (lowest score); a spec rejection only when nothing ever built. */
  result: BuildDeckResult;
  /** Findings on `result`. */
  findings: ReviewFinding[];
  rounds: LookAndFixRound[];
  visionUsed: boolean;
}

/** Style rule ids a fix count can name. */
export type StyleFixRule = "S1" | "S2" | "S3" | "S4";

/**
 * How many writing-style findings (S1..S4) the kept revisions removed: the
 * first build's count per rule minus the shipped build's. Rules with nothing
 * removed are left out, so no style (or no kept revision) gives `{}`.
 */
export function styleFixCounts(
  rounds: readonly LookAndFixRound[],
  shipped: readonly ReviewFinding[],
): Partial<Record<StyleFixRule, number>> {
  const first = rounds.find((r) => r.round === 0)?.findings ?? [];
  const count = (list: readonly ReviewFinding[], rule: string) => list.filter((f) => f.rule === rule).length;
  const out: Partial<Record<StyleFixRule, number>> = {};
  for (const rule of ["S1", "S2", "S3", "S4"] as const) {
    const fixed = count(first, rule) - count(shipped, rule);
    if (fixed > 0) out[rule] = fixed;
  }
  return out;
}

/** Lower is better. Errors outweigh any number of warnings; unfixable findings do not count. */
export function scoreFindings(findings: readonly ReviewFinding[]): number {
  return findings.filter((f) => f.fixable).reduce((n, f) => n + (f.severity === "error" ? 100 : 1), 0);
}

export const visionRules = (format: "deck" | "workbook") =>
  new Set(rulesFor(format).filter((r) => r.checkedBy.includes("vision")).map((r) => r.id));
const DECK_VISION_RULES = visionRules("deck");

/** Internal to the loops (not re-exported from the package). What one build looks like to the round engine; `spec` is null when the input did not parse. */
export interface Assessed<S, B> {
  built: B;
  spec: S | null;
  findings: ReviewFinding[];
  score: number;
  ms: number;
  visionError?: string;
  /** Why the input was rejected, when `spec` is null. */
  rejection?: string;
}

/**
 * The round engine both formats share: revise the best build's fixable
 * findings, keep a revision only if it parses, changes something and does not
 * score worse; stop at the first rejected revision or when nothing is left.
 */
export async function runRounds<S, B>(
  first: Assessed<S, B>,
  maxRounds: number,
  revise: ((input: ReviseInput<S>) => Promise<unknown>) | undefined,
  assess: (input: unknown, round: number) => Promise<Assessed<S, B>>,
  diff: (before: S, after: S) => string[],
): Promise<{ best: Assessed<S, B>; rounds: LookAndFixRound[] }> {
  const rounds: LookAndFixRound[] = [
    { round: 0, findings: first.findings, score: first.score, changes: [], visionError: first.visionError, ms: first.ms },
  ];
  let best = first;
  for (let round = 1; round <= maxRounds && revise; round++) {
    const fixable = best.findings.filter((f) => f.fixable);
    if (fixable.length === 0 || best.spec === null) break;
    const t0 = Date.now();
    let revised: unknown;
    try {
      revised = await revise({ spec: best.spec, findings: fixable, feedback: formatFindings(fixable), round });
    } catch (e) {
      rounds.push({ round, findings: [], score: best.score, changes: [], rejected: `reviser failed: ${e instanceof Error ? e.message : String(e)}`, ms: Date.now() - t0 });
      break;
    }
    const next = await assess(revised, round);
    const changes = next.spec === null ? [] : diff(best.spec, next.spec);
    const entry: LookAndFixRound = { round, findings: next.findings, score: next.score, changes, visionError: next.visionError, ms: Date.now() - t0 + next.ms };
    if (next.spec === null) {
      entry.rejected = `revision does not parse: ${next.rejection ?? ""}`;
    } else if (changes.length === 0) {
      entry.rejected = "revision changed nothing";
    } else if (next.score > best.score) {
      entry.rejected = `revision scores worse (${next.score} > ${best.score})`;
    } else {
      best = next;
    }
    rounds.push(entry);
    if (entry.rejected) break;
  }
  return { best, rounds };
}

export const clampRounds = (n: number | undefined) => Math.min(2, Math.max(0, n ?? 2));

export async function lookAndFixDeck(input: unknown, opts: LookAndFixDeckOptions = {}): Promise<LookAndFixDeckResult> {
  const checklist = reviewChecklist("deck");
  let visionUsed = false;

  const assess = async (spec: unknown, round: number): Promise<Assessed<DeckSpec, BuildDeckResult>> => {
    const t0 = Date.now();
    const built = await buildDeck(spec, opts);
    if (!built.ok) {
      const findings = findingsFromIssues(built.issues, "spec");
      const rejection = formatIssues(built.issues.filter((i) => i.severity === "error")).slice(0, 400);
      return { built, spec: null, findings, score: Number.POSITIVE_INFINITY, ms: Date.now() - t0, rejection };
    }
    const findings = [
      ...findingsFromIssues(built.warnings, "compile"),
      ...reviewDeckSpec(built.spec),
      ...styleFindings(deckTexts(built.spec), opts.style),
    ];
    let visionError: string | undefined;
    if (opts.vision && built.slides?.length) {
      try {
        const seen = await opts.vision({ slides: built.slides, spec: built.spec, checklist, round });
        visionUsed = true;
        findings.push(...keepVision(seen, DECK_VISION_RULES, opts.maxVisionFindings));
      } catch (e) {
        visionError = e instanceof Error ? e.message : String(e);
      }
    }
    return { built, spec: built.spec, findings, score: scoreFindings(findings), ms: Date.now() - t0, visionError };
  };

  const { best, rounds } = await runRounds(await assess(input, 0), clampRounds(opts.maxRounds), opts.revise, assess, diffDeckSpecs);
  return { result: best.built, findings: best.findings, rounds, visionUsed };
}

/** Vision findings outside the format's vision rules (or with no message) are discarded. */
export function keepVision(seen: readonly VisionFinding[], rules: ReadonlySet<string>, max = 12): ReviewFinding[] {
  return seen
    .filter((f) => rules.has(f.rule) && f.message?.trim())
    .slice(0, max)
    .map((f) => ({ ...f, source: "vision" as const, fixable: true }));
}

const slideLabel = (s: DeckSpec["slides"][number], i: number) => `${s.id ?? `#${i + 1}`} (${s.kind})`;

function itemCount(s: DeckSpec["slides"][number]): number {
  switch (s.kind) {
    case "bullets":
      return s.bullets.length;
    case "twoColumn":
      return s.left.bullets.length + s.right.bullets.length;
    case "table":
      return s.rows.length;
    case "stat":
      return s.stats.length;
    case "timeline":
      return s.steps.length;
    case "chart":
      return s.chart.categories.length;
    case "imageText":
      return s.bullets?.length ?? 0;
    case "cards":
      return s.cards.length;
    case "decision":
      return s.fields.length;
    case "agenda":
      return s.items.length;
    case "comparison":
      return s.rows.length;
    case "kpis":
      return s.items.length;
    default:
      return 0;
  }
}

/** JSON with sorted keys: a re-parsed spec reorders keys without changing anything. */
function canonical(value: unknown): string {
  return JSON.stringify(value, (_k, v) =>
    v && typeof v === "object" && !Array.isArray(v)
      ? Object.fromEntries(Object.entries(v as Record<string, unknown>).sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0)))
      : v,
  );
}

/** Human-readable change log between two specs, matched by slide id. For the round log and the audit trail. */
export function diffDeckSpecs(before: DeckSpec, after: DeckSpec): string[] {
  const out: string[] = [];
  const key = (s: DeckSpec["slides"][number], i: number) => s.id ?? `#${i}`;
  const prev = new Map(before.slides.map((s, i) => [key(s, i), { s, i }]));
  const nextIds = new Set(after.slides.map(key));

  after.slides.forEach((s, i) => {
    const was = prev.get(key(s, i));
    if (!was) {
      out.push(`added slide ${slideLabel(s, i)} at ${i + 1}`);
      return;
    }
    const label = slideLabel(s, i);
    if (was.s.kind !== s.kind) out.push(`slide ${s.id ?? i + 1}: ${was.s.kind} -> ${s.kind}`);
    if (was.s.title !== s.title) out.push(`slide ${label}: title "${was.s.title}" -> "${s.title}"`);
    const [a, b] = [itemCount(was.s), itemCount(s)];
    if (was.s.kind === s.kind && a !== b) out.push(`slide ${label}: ${a} -> ${b} items`);
    else if (was.s.kind === s.kind && canonical(was.s) !== canonical(s) && was.s.title === s.title) {
      out.push(`slide ${label}: content edited`);
    }
  });
  before.slides.forEach((s, i) => {
    if (!nextIds.has(key(s, i))) out.push(`removed slide ${slideLabel(s, i)}`);
  });
  const order = (d: DeckSpec) => d.slides.map((s, i) => key(s, i)).filter((k) => prev.has(k) && nextIds.has(k));
  if (out.length === 0 && order(before).join() !== order(after).join()) out.push("slides reordered");
  if (canonical(before.theme) !== canonical(after.theme)) out.push("theme changed");
  for (const k of ["title", "footer", "lang", "aspect", "slideNumbers"] as const) {
    if (before[k] !== after[k]) out.push(`${k}: ${String(before[k])} -> ${String(after[k])}`);
  }
  return out;
}

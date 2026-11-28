import { findOfficeTools, renderToPngs } from "@vatsonai/office-render";
import { checkWorkbookSpec, formatIssues, reviewChecklist, type StyleTarget, type WorkbookSpec } from "@vatsonai/office-spec";
import { buildWorkbook, type BuildWorkbookOptions, type BuildWorkbookResult } from "../xlsx/build";
import { type ReviewFinding, styleFindings } from "./deck-review";
import {
  type Assessed,
  clampRounds,
  keepVision,
  type LookAndFixRound,
  type ReviseInput,
  runRounds,
  scoreFindings,
  type VisionFinding,
  visionRules,
} from "./look-and-fix";
import { findingsFromFormulaErrors, findingsFromWorkbookIssues, reviewWorkbookSpec, workbookTexts } from "./workbook-review";

// The workbook twin of the deck loop: build (compile + forced
// LibreOffice recalc when installed) -> W-rule findings: recalc errors (W6,
// errors), spec warnings and the machine checks, plus an optional vision
// review of the printed pages -> the reviser edits the spec -> rebuild, same
// round/score/keep-best contract as `lookAndFixDeck`. A build with formula
// errors is still a usable file: it competes on score like any other.

export type WorkbookReviseInput = ReviseInput<WorkbookSpec>;
export type WorkbookReviser = (input: WorkbookReviseInput) => Promise<unknown>;

export interface WorkbookVisionInput {
  /** The workbook printed to pages (LibreOffice PDF export), first `maxVisionPages` only. */
  pages: Uint8Array[];
  spec: WorkbookSpec;
  /** `reviewChecklist("workbook")`. */
  checklist: string;
  round: number;
}
export type WorkbookVisionReviewer = (input: WorkbookVisionInput) => Promise<VisionFinding[]>;

export interface LookAndFixWorkbookOptions extends BuildWorkbookOptions {
  revise?: WorkbookReviser;
  vision?: WorkbookVisionReviewer;
  /** Revision rounds after the first build. Default 2, capped at 2. */
  maxRounds?: number;
  maxVisionFindings?: number;
  /** Printed pages sent to the vision reviewer. Default 6. */
  maxVisionPages?: number;
  /** The active writing style's checkable targets (S1..S4). Unset = no style findings. */
  style?: StyleTarget | null;
}

export interface LookAndFixWorkbookResult {
  /** The best build seen; a `formulas` result is a usable file with error cells. */
  result: BuildWorkbookResult;
  findings: ReviewFinding[];
  rounds: LookAndFixRound[];
  visionUsed: boolean;
}

const WORKBOOK_VISION_RULES = visionRules("workbook");

export async function lookAndFixWorkbook(input: unknown, opts: LookAndFixWorkbookOptions = {}): Promise<LookAndFixWorkbookResult> {
  const checklist = reviewChecklist("workbook");
  // Resolve LibreOffice once: every round recalcs, the vision step renders.
  const tools = opts.recalc === "never" ? null : opts.tools === undefined ? findOfficeTools() : opts.tools;
  let visionUsed = false;

  const assess = async (raw: unknown, round: number): Promise<Assessed<WorkbookSpec, BuildWorkbookResult>> => {
    const t0 = Date.now();
    const built = await buildWorkbook(raw, { ...opts, tools });
    if (!built.ok && built.stage === "spec") {
      const rejection = formatIssues(built.issues.filter((i) => i.severity === "error")).slice(0, 400);
      const findings = findingsFromWorkbookIssues(built.issues);
      return { built, spec: null, findings, score: Number.POSITIVE_INFINITY, ms: Date.now() - t0, rejection };
    }
    const { spec } = built;
    const findings = [
      ...(built.ok ? [] : findingsFromFormulaErrors(spec, built.errors)),
      ...findingsFromWorkbookIssues(checkWorkbookSpec(spec).filter((i) => i.severity === "warning")),
      ...reviewWorkbookSpec(spec),
      ...styleFindings(workbookTexts(spec), opts.style),
    ];
    let visionError: string | undefined;
    if (opts.vision) {
      if (!tools) {
        visionError = "LibreOffice not available; no pages to review";
      } else {
        try {
          const { pages } = await renderToPngs(built.bytes, "xlsx", { tools, locale: spec.locale, timeoutMs: opts.timeoutMs });
          const seen = await opts.vision({ pages: pages.slice(0, opts.maxVisionPages ?? 6), spec, checklist, round });
          visionUsed = true;
          findings.push(...keepVision(seen, WORKBOOK_VISION_RULES, opts.maxVisionFindings));
        } catch (e) {
          visionError = e instanceof Error ? e.message : String(e);
        }
      }
    }
    return { built, spec, findings, score: scoreFindings(findings), ms: Date.now() - t0, visionError };
  };

  const { best, rounds } = await runRounds(await assess(input, 0), clampRounds(opts.maxRounds), opts.revise, assess, diffWorkbookSpecs);
  return { result: best.built, findings: best.findings, rounds, visionUsed };
}

/**
 * JSON with sorted keys and no `id`s, so a re-parsed spec does not read as
 * edited: the parser numbers sheet/table/chart ids across the whole workbook,
 * so moving one sheet renumbers every id after it.
 */
function canonical(value: unknown): string {
  return JSON.stringify(value, (_k, v) =>
    v && typeof v === "object" && !Array.isArray(v)
      ? Object.fromEntries(
          Object.entries(v as Record<string, unknown>)
            .filter(([k]) => k !== "id")
            .sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0)),
        )
      : v,
  );
}

type Sheet = WorkbookSpec["sheets"][number];

function diffList<T>(label: string, before: readonly T[] | undefined, after: readonly T[] | undefined, key: (t: T, i: number) => string): string[] {
  const a = new Map((before ?? []).map((t, i) => [key(t, i), canonical(t)]));
  const b = new Map((after ?? []).map((t, i) => [key(t, i), canonical(t)]));
  let added = 0;
  let removed = 0;
  let edited = 0;
  for (const [k, v] of b) {
    if (!a.has(k)) added++;
    else if (a.get(k) !== v) edited++;
  }
  for (const k of a.keys()) if (!b.has(k)) removed++;
  const parts = [added && `${added} added`, edited && `${edited} edited`, removed && `${removed} removed`].filter(Boolean);
  return parts.length ? [`${label}: ${parts.join(", ")}`] : [];
}

/** Change log between two workbook specs, sheets matched by name. For the round log and the audit trail. */
export function diffWorkbookSpecs(before: WorkbookSpec, after: WorkbookSpec): string[] {
  const out: string[] = [];
  const prev = new Map(before.sheets.map((s) => [s.name.toLowerCase(), s]));
  const next = new Set(after.sheets.map((s) => s.name.toLowerCase()));
  for (const s of after.sheets) {
    const was = prev.get(s.name.toLowerCase());
    if (!was) {
      out.push(`added sheet "${s.name}"`);
      continue;
    }
    const label = (what: string) => `sheet "${s.name}" ${what}`;
    out.push(
      ...diffList(label("cells"), was.cells, s.cells, (c) => c.ref.replaceAll("$", "").toUpperCase()),
      ...diffList(label("tables"), was.tables, s.tables, (t, i) => t.name ?? `#${i}`),
      ...diffList(label("charts"), was.charts, s.charts, (_c, i) => `#${i}`),
    );
    const rest = (x: Sheet) => canonical({ ...x, cells: undefined, tables: undefined, charts: undefined });
    if (rest(was) !== rest(s)) out.push(label("layout edited"));
  }
  for (const s of before.sheets) if (!next.has(s.name.toLowerCase())) out.push(`removed sheet "${s.name}"`);
  const order = (w: WorkbookSpec) => w.sheets.map((s) => s.name.toLowerCase()).filter((n) => prev.has(n) && next.has(n));
  if (order(before).join("\u0000") !== order(after).join("\u0000")) out.push("sheets reordered");
  out.push(
    ...diffList("names", before.names, after.names, (n) => n.name.toLowerCase()),
    ...diffList("styles", before.styles, after.styles, (s) => s.id),
  );
  for (const k of ["title", "locale"] as const) if (before[k] !== after[k]) out.push(`${k}: ${String(before[k])} -> ${String(after[k])}`);
  if (canonical(before.font) !== canonical(after.font)) out.push("font changed");
  return out;
}

import {
  findOfficeTools,
  type FormulaError,
  type OfficeTools,
  type PackageReport,
  recalcWorkbook,
  scanWorkbook,
  validatePackage,
} from "@vatsonai/office-render";
import { formatIssues, layoutWorkbookSpec, parseWorkbookSpec, type SpecIssue, type WorkbookSpec } from "@vatsonai/office-spec";
import { cachedValuesOf, copyCachedValues, type Cached, withoutNotes, writeCachedValues } from "./cached-values";
import { fillChartCaches } from "./chart-caches";
import { applyXlsxTemplate, workbookFontFromTemplate } from "../template/xlsx";
import { compileWorkbook, type CompileWorkbookOptions } from "./compile";
import { evaluateWorkbookSpec } from "./evaluate";
import { expandWaterfalls } from "./waterfall";

// The workbook pipeline a tool calls: parse + check the model's spec, compile,
// recalculate with LibreOffice when it is installed (Trigger workers, local dev;
// not on serverless hosts), copy the results back, scan for formula errors, validate the
// package. Without LibreOffice, IronCalc evaluates the formulas so cells and
// chart caches still carry real values (no error scan then: LibreOffice is the
// checker). Every failure comes back as `feedback` text for one fix round.

export interface BuildWorkbookOptions extends CompileWorkbookOptions {
  /** "auto" (default): recalc when LibreOffice is found. "never": skip. "always": throw without it. */
  recalc?: "auto" | "always" | "never";
  /** Override tool discovery (tests); `null` means "not installed". */
  tools?: OfficeTools | null;
  timeoutMs?: number;
  /** "auto" (default): IronCalc fills cached values when LibreOffice did not run. "never": skip. */
  evaluate?: "auto" | "never";
  /** Directory resolving `@ironcalc/nodejs` for the evaluation child (default: cwd). */
  evaluateResolveFrom?: string;
  /** An .xlsx (or .xltx) whose theme, default font, header style, cell styles and table style the workbook inherits. */
  template?: Uint8Array;
}

export interface BuiltWorkbook {
  ok: true;
  bytes: Uint8Array;
  spec: WorkbookSpec;
  warnings: SpecIssue[];
  /** True when cached values come from a real recalculation (else they are 0 and Excel recalculates on open). */
  recalculated: boolean;
  /** Who wrote the formula cells' cached values; null = compiler placeholders (0). */
  cachedValuesBy: "libreoffice" | "ironcalc" | null;
  formulaCount: number;
  package: PackageReport;
  ms: { compile: number; recalc: number };
  /** Warnings for the model; empty when there is nothing to improve. */
  feedback: string;
  /** Present when a template was applied: what it changed. */
  template?: { notes: string[] };
}

export interface WorkbookSpecRejected {
  ok: false;
  stage: "spec";
  issues: SpecIssue[];
  feedback: string;
}

export interface WorkbookFormulaErrors {
  ok: false;
  stage: "formulas";
  /** The compiled file, usable but with error values in the cells listed. */
  bytes: Uint8Array;
  spec: WorkbookSpec;
  errors: FormulaError[];
  feedback: string;
}

export type BuildWorkbookResult = BuiltWorkbook | WorkbookSpecRejected | WorkbookFormulaErrors;

export function formatFormulaErrors(errors: readonly FormulaError[]): string {
  return errors
    .map((e) => `ERROR '${e.sheet}'!${e.ref}${e.formula ? ` =${e.formula}` : ""}: evaluates to ${e.error}`)
    .join("\n");
}

const isBool = (v: unknown) => typeof v === "boolean";

function hasBooleans(spec: WorkbookSpec): boolean {
  return spec.sheets.some((s) => s.cells.some((c) => isBool(c.value)) || s.tables?.some((t) => t.rows.some((r) => r.some(isBool))));
}

/**
 * LibreOffice has no boolean type: TRUE is 1, so SUM or SUBTOTAL over a range
 * with a TRUE in it counts it, where Excel leaves it out. When the workbook has
 * booleans, numeric results the built-in evaluator (Excel's rules) computes
 * differently replace LibreOffice's; every other cached value stays.
 */
async function excelBooleanSums(bytes: Uint8Array, spec: WorkbookSpec, opts: BuildWorkbookOptions): Promise<Uint8Array> {
  const evaluated = await evaluateWorkbookSpec(spec, { resolveFrom: opts.evaluateResolveFrom, timeoutMs: opts.timeoutMs });
  if (!evaluated) return bytes;
  const current = await cachedValuesOf(bytes);
  const fixes = new Map<string, Map<string, Cached>>();
  for (const [sheet, values] of evaluated.values) {
    for (const [ref, c] of values) {
      const lo = current.get(sheet)?.get(ref);
      if (c.t === "n" && lo?.t === "n" && Number(lo.v) !== Number(c.v)) {
        if (!fixes.has(sheet)) fixes.set(sheet, new Map());
        fixes.get(sheet)!.set(ref, c);
      }
    }
  }
  return fixes.size ? (await writeCachedValues(bytes, fixes)).bytes : bytes;
}

export async function buildWorkbook(input: unknown, opts: BuildWorkbookOptions = {}): Promise<BuildWorkbookResult> {
  const parsed = parseWorkbookSpec(input);
  if (!parsed.ok) {
    return { ok: false, stage: "spec", issues: parsed.issues, feedback: formatIssues(parsed.issues) };
  }
  const { warnings } = parsed;
  // A template's default font goes into the spec, so every cell format carries it.
  const templateFont = opts.template ? workbookFontFromTemplate(opts.template) : null;
  const spec = templateFont ? { ...parsed.spec, font: templateFont } : parsed.spec;
  // The file's layout (title row, attached headers): compile and evaluate the same cells.
  const laidOut = expandWaterfalls(layoutWorkbookSpec(spec));

  const t0 = Date.now();
  let bytes = await compileWorkbook(laidOut, { provenance: opts.provenance });
  const templated = opts.template ? await applyXlsxTemplate(bytes, opts.template, laidOut) : null;
  if (templated) {
    bytes = templated.bytes;
    if (templateFont && parsed.spec.font) templated.notes.push({ message: "The template's default font replaced the spec's font." });
  }
  const compileMs = Date.now() - t0;

  const mode = opts.recalc ?? "auto";
  const tools = mode === "never" ? null : opts.tools === undefined ? findOfficeTools() : opts.tools;
  if (mode === "always" && !tools) {
    throw new Error("LibreOffice is required for recalc but was not found");
  }

  let recalculated = false;
  let recalcMs = 0;
  let errors: FormulaError[] = [];
  let formulaCount: number;
  // In auto mode a LibreOffice failure (a crash, a hang past the timeout) falls back to the built-in evaluator.
  const t1 = Date.now();
  const recalc = tools
    ? await recalcWorkbook(await withoutNotes(bytes), { tools, locale: spec.locale, timeoutMs: opts.timeoutMs }).catch((e: unknown) => {
        if (mode === "always") throw e;
        warnings.push({ path: "(root)", severity: "warning", message: `LibreOffice recalculation failed (${e instanceof Error ? e.message.split("\n")[0]!.slice(0, 120) : String(e)}); cached values come from the built-in evaluator` });
        return null;
      })
    : null;
  if (recalc) {
    bytes = (await copyCachedValues(bytes, recalc.bytes)).bytes;
    if (hasBooleans(laidOut)) bytes = await excelBooleanSums(bytes, laidOut, opts);
    recalcMs = Date.now() - t1;
    recalculated = true;
    errors = recalc.errors;
    formulaCount = recalc.formulaCount;
  } else {
    formulaCount = (await scanWorkbook(bytes)).formulaCount;
  }

  let cachedValuesBy: BuiltWorkbook["cachedValuesBy"] = recalculated ? "libreoffice" : null;
  if (!recalculated && formulaCount > 0 && (opts.evaluate ?? "auto") === "auto") {
    const t2 = Date.now();
    const evaluated = await evaluateWorkbookSpec(laidOut, { resolveFrom: opts.evaluateResolveFrom, timeoutMs: opts.timeoutMs });
    if (evaluated && evaluated.values.size > 0) {
      const written = await writeCachedValues(bytes, evaluated.values);
      if (written.filled > 0) {
        bytes = written.bytes;
        cachedValuesBy = "ironcalc";
      }
    }
    recalcMs += Date.now() - t2;
  }
  if (cachedValuesBy) bytes = (await fillChartCaches(bytes)).bytes;

  if (errors.length > 0) {
    // Recalc errors cite the file's cells, so their spec paths come from the laid-out spec (same cell order).
    return { ok: false, stage: "formulas", bytes, spec: laidOut, errors, feedback: formatFormulaErrors(errors) };
  }
  const report = await validatePackage(bytes, "xlsx");
  return {
    ok: true,
    bytes,
    spec,
    warnings,
    recalculated,
    cachedValuesBy,
    formulaCount,
    package: report,
    ms: { compile: compileMs, recalc: recalcMs },
    feedback: formatIssues(warnings),
    ...(templated ? { template: { notes: templated.notes.map((n) => n.message) } } : {}),
  };
}

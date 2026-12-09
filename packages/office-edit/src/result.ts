import type { ZodType } from "zod";
import { EditError } from "./errors";
import type { PartChanges } from "./package";

export interface EditOptions {
  /** Run every op and report what would change, without returning bytes. */
  dryRun?: boolean;
}

export interface EditSuccess {
  ok: true;
  dryRun: boolean;
  /** The edited file; absent in a dry run. */
  bytes?: Uint8Array;
  /** One line per op: what changed. */
  changes: string[];
  /** Package parts written, added and removed; every other part is byte-identical. */
  parts: PartChanges;
  /** Things to check, e.g. formulas that now read #REF!. */
  warnings: string[];
}

export interface EditFailure {
  ok: false;
  /** 1-based op number that failed, when one did. */
  op?: number;
  error: string;
  /** Nearest anchors that exist, for a corrected plan. */
  candidates: string[];
}

export type EditResult = EditSuccess | EditFailure;

/** Parses a plan with zod; issues come back as one failure. */
export function parsePlan<T>(schema: ZodType<T>, plan: unknown): { ok: true; plan: T } | EditFailure {
  const parsed = schema.safeParse(plan);
  if (parsed.success) return { ok: true, plan: parsed.data };
  const lines = parsed.error.issues.slice(0, 8).map((i) => `${i.path.map(String).join(".") || "plan"}: ${i.message}`);
  return { ok: false, error: `The edit plan is not valid: ${lines.join("; ")}`, candidates: [] };
}

/** Runs ops in order; the first EditError stops the plan and names the op. */
export async function runOps<Op>(ops: readonly Op[], run: (op: Op, index: number) => Promise<string | string[]> | string | string[], changes: string[]): Promise<EditFailure | null> {
  for (let i = 0; i < ops.length; i++) {
    try {
      const out = await run(ops[i]!, i);
      changes.push(...(Array.isArray(out) ? out : [out]).map((line) => `${i + 1}. ${line}`));
    } catch (err) {
      if (err instanceof EditError) return { ok: false, op: i + 1, error: `Op ${i + 1} (${(ops[i] as { op?: string }).op ?? "?"}): ${err.message}`, candidates: err.candidates };
      throw err;
    }
  }
  return null;
}

/** Short quoted text for change lines. */
export function q(s: string, max = 60): string {
  const t = s.replace(/\s+/g, " ").trim();
  return `"${t.length > max ? `${t.slice(0, max - 3)}...` : t}"`;
}

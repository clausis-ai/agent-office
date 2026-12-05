import { z } from "zod";

/** RRGGBB without `#`; the compilers add whatever prefix the engine wants. */
export const HexColorSchema = z
  .string()
  .regex(/^#?[0-9A-Fa-f]{6}$/, "Colour must be RRGGBB hex")
  .transform((v) => v.replace(/^#/, "").toUpperCase());

/**
 * Stable id for a sheet, slide, chart or table. Optional in the model's output;
 * `normalize*` fills missing ones so later edits (and a CRDT) can address them.
 */
export const SpecIdSchema = z
  .string()
  .min(1)
  .max(64)
  .regex(/^[A-Za-z0-9_-]+$/, "Ids are letters, digits, '-' and '_'");

/** BCP 47 tag such as `en-US`, `de-DE`, `cs-CZ`. Drives number/date display and run `lang`. */
export const LocaleSchema = z
  .string()
  .regex(/^[a-z]{2,3}(-[A-Z]{2})?$/, "Locale must look like en-US");

export interface SpecIssue {
  /** Dotted path into the spec, e.g. `sheets[1].cells[4].formula`. */
  path: string;
  severity: "error" | "warning";
  message: string;
  /** Design rule id the issue cites (e.g. `P1`), when a check maps to one. */
  rule?: string;
}

/** Renders issues as short lines the model can act on in a fix round. */
export function formatIssues(issues: readonly SpecIssue[]): string {
  return issues
    .map((i) => `${i.severity === "error" ? "ERROR" : "WARN"} ${i.path}: ${i.message}`)
    .join("\n");
}

/** Converts a zod error into the same issue shape as the semantic checks. */
export function zodIssues(error: z.ZodError): SpecIssue[] {
  return error.issues.map((i) => ({
    path: formatPath(i.path),
    severity: "error" as const,
    message: i.message,
  }));
}

export function formatPath(path: readonly PropertyKey[]): string {
  let out = "";
  for (const p of path) {
    const key = typeof p === "symbol" ? String(p) : p;
    out += typeof key === "number" ? `[${key}]` : out ? `.${key}` : key;
  }
  return out || "(root)";
}

// Findings the create tools hand back to the model: spec issues, formula
// errors and layout (fit) warnings, each with the design rule it cites.

export interface Finding {
  severity: "error" | "warning";
  /** Dotted spec path, e.g. `slides[2].bullets[1]`. */
  path: string;
  message: string;
  /** Design rule id (W1.., D1.., P1..) when one applies. */
  rule?: string;
}

/** Most findings returned in one result; the rest are counted. */
export const MAX_FINDINGS = 40;

interface FindingLike {
  severity: "error" | "warning";
  path: string;
  message: string;
  rule?: string;
}

/** Merges finding lists, drops repeats (same path and message), errors first, capped. */
export function mergeFindings(...lists: readonly (readonly FindingLike[])[]): { findings: Finding[]; omittedFindings: number } {
  const seen = new Set<string>();
  const all: Finding[] = [];
  for (const list of lists) {
    for (const f of list) {
      const key = `${f.path}\u0000${f.message}`;
      if (seen.has(key)) continue;
      seen.add(key);
      all.push(f.rule && f.rule !== "-" ? { severity: f.severity, path: f.path, message: f.message, rule: f.rule } : { severity: f.severity, path: f.path, message: f.message });
    }
  }
  all.sort((a, b) => (a.severity === b.severity ? 0 : a.severity === "error" ? -1 : 1));
  return { findings: all.slice(0, MAX_FINDINGS), omittedFindings: Math.max(0, all.length - MAX_FINDINGS) };
}

export function formatFindingLines(findings: readonly Finding[], omitted = 0): string {
  const lines = findings.map((f) => `- ${f.severity === "error" ? "ERROR" : "WARN"}${f.rule ? ` [${f.rule}]` : ""} ${f.path}: ${f.message}`);
  if (omitted > 0) lines.push(`- ... and ${omitted} more`);
  return lines.join("\n");
}

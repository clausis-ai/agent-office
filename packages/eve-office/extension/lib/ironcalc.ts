import { createRequire } from "node:module";
import { dirname } from "node:path";

// The workbook compiler runs IronCalc in a child process that loads
// `@ironcalc/nodejs` with `require`, starting from a directory we pass. The
// agent's working directory is the wrong place (an agent need not have the
// package there), so resolve it from where this module was loaded: eve keeps
// `@ironcalc/nodejs` as an external dependency with its normal package
// layout, so Node finds it from here. Returns undefined when it cannot be
// found; the compiler then tries the working directory, and without IronCalc
// it leaves formula results for Excel to compute on open.

let cached: string | undefined | null = null;

export function ironcalcResolveFrom(): string | undefined {
  if (cached !== null) return cached;
  try {
    cached = dirname(createRequire(import.meta.url).resolve("@ironcalc/nodejs"));
  } catch {
    cached = undefined;
  }
  return cached;
}

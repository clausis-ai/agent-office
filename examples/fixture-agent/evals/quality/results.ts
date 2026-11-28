// Workbooks: the formulas must compute the results the brief implies. The
// spec is evaluated with IronCalc (no LibreOffice), and each expected result
// must appear among the computed cell values. A formula that reads the wrong
// row computes a number nobody asked for, and this check catches it.

import { join } from "node:path";
import { pathToFileURL } from "node:url";

import { parseWorkbookSpec } from "@vatsonai/office-spec";

import type { Brief } from "./briefs";
import type { CheckResult } from "./checks";

// Paths from the agent folder (where `eve eval` runs). IronCalc is a dependency
// of the extension; the compiler's child process resolves it from there.
const resolveFrom = join(process.cwd(), "node_modules/@vatsonai/eve-office");
const compilerEntry = join(process.cwd(), "node_modules/@vatsonai/office-compile/dist/index.js");

export async function checkResults(brief: Brief, input: Record<string, unknown>): Promise<CheckResult | null> {
  if (!brief.results) return null;
  const parsed = parseWorkbookSpec(input.spec);
  if (!parsed.ok) return { id: "results", pass: false, items: ["spec does not parse"] };
  // Loaded by path at run time: bundling the compiler into the eval would pull in IronCalc's native binary.
  const compiler = pathToFileURL(compilerEntry).href;
  const { evaluateWorkbookSpec } = (await import(compiler)) as typeof import("@vatsonai/office-compile");
  const evaluated = await evaluateWorkbookSpec(parsed.spec, { resolveFrom });
  if (!evaluated) return { id: "results", pass: false, items: ["IronCalc could not evaluate the workbook"] };
  const numbers: number[] = [];
  for (const sheet of evaluated.values.values()) for (const cell of sheet.values()) if (cell.t === "n") numbers.push(Number(cell.v));
  const missing = brief.results.filter((r) => !r.values.some((v) => numbers.some((n) => Math.abs(n - v) <= r.tolerance)));
  return { id: "results", pass: missing.length === 0, items: missing.map((r) => `no cell computes ${r.label} (${r.values[0]})`) };
}

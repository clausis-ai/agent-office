import { execFile } from "node:child_process";
import { mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import { promisify } from "node:util";
import { parseCellRef, type CellValue, type WorkbookSpec } from "@vatsonai/office-spec";
import type { Cached } from "./cached-values";
import { expandThisRow } from "./post-pass";

// Formula results without LibreOffice (serverless hosts have none): the spec's cells, table
// rows and defined names are replayed into an empty IronCalc model and every
// formula cell is read back. The compiled file keeps fullCalcOnLoad, so Excel
// still recalculates on open; these values serve viewers that do not calculate
// (grid viewers, previews, mail clients) and the chart caches.
//
// Isolation: a napi panic aborts the whole process, so IronCalc runs in a
// short-lived child node process.
// Raw numbers: IronCalc only returns formatted text, so formula cells wear a
// 15-significant-digit scientific format that `Number()` parses back exactly.
// Cells IronCalc cannot evaluate (errors, structured table references it does
// not know) are left out: their cached value stays as compiled.

export interface EvaluateOptions {
  /** Directory whose `node_modules` resolves `@ironcalc/nodejs` (default: this package's own location, then the cwd). */
  resolveFrom?: string;
  timeoutMs?: number;
}

export interface EvaluatedWorkbook {
  /** Sheet name -> cell ref -> cached value for the cell's `<v>`. */
  values: Map<string, Map<string, Cached>>;
  /** Formula cells IronCalc evaluated to an error or could not evaluate. */
  unevaluated: number;
}

interface InputCell {
  row: number;
  column: number;
  input: string;
  formula: boolean;
}

/** SUBTOTAL codes of the engine's table totals row (ignore hidden rows, like Excel's). */
const TOTAL_CODE: Record<string, number> = { sum: 109, average: 101, count: 103, max: 104, min: 105 };

// Three exponent digits: with E+00, IronCalc writes 1e100 as "E+10100" and 1e-300 as "E-30300".
const RAW_NUMBER_FORMAT = "0.00000000000000E+000";

const CHILD_SCRIPT = `
const fs = require("node:fs");
const { createRequire } = require("node:module");
const [, inPath, outPath, ...requireBases] = process.argv;
const load = () => {
  for (const base of requireBases) {
    try { return createRequire(base)("@ironcalc/nodejs"); } catch {}
  }
  throw new Error("@ironcalc/nodejs not found");
};
const { Model } = load();
const job = JSON.parse(fs.readFileSync(inPath, "utf8"));
const model = new Model("workbook", "en", "UTC", "en");
job.sheets.forEach((sheet, i) => {
  if (i > 0) model.newSheet();
  model.renameSheet(i, sheet.name);
});
for (const n of job.names) model.newDefinedName(n.name, null, n.ref);
job.sheets.forEach((sheet, i) => {
  for (const c of sheet.cells) {
    model.setUserInput(i, c.row, c.column, c.input);
    if (c.formula) {
      const style = model.getCellStyle(i, c.row, c.column);
      style.num_fmt = ${JSON.stringify(RAW_NUMBER_FORMAT)};
      model.setCellStyle(i, c.row, c.column, style);
    }
  }
});
model.evaluate();
const out = job.sheets.map((sheet, i) =>
  sheet.cells
    .filter((c) => c.formula)
    .map((c) => [c.row, c.column, model.getCellType(i, c.row, c.column), model.getFormattedCellValue(i, c.row, c.column)]),
);
fs.writeFileSync(outPath, JSON.stringify(out));
`;

const execFileAsync = promisify(execFile);

function inputFor(value: CellValue | undefined): string | null {
  if (typeof value === "number") return Number.isFinite(value) ? String(value) : null;
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  if (typeof value === "string" && value !== "") return `'${value}`;
  return null;
}

/**
 * `Orders[Amount]` as the plain range `'Data'!$E$2:$E$50001`: IronCalc does not
 * resolve structured references. Only the simple column form is rewritten.
 */
export function plainTableRefs(spec: WorkbookSpec): (formula: string) => string {
  const tables = new Map<string, { sheet: string; at: { row: number; col: number }; columns: string[]; rows: number }>();
  for (const sheet of spec.sheets) {
    for (const t of sheet.tables ?? []) {
      const at = parseCellRef(t.at);
      if (t.name && at) tables.set(t.name.toLowerCase(), { sheet: sheet.name, at, columns: t.columns.map((c) => c.header.toLowerCase()), rows: Math.max(t.rows.length, 1) });
    }
  }
  if (!tables.size) return (f) => f;
  return (formula) =>
    formula.replace(/([A-Za-z_][A-Za-z0-9_.]*)\[([^[\]#@]+)\]/g, (m, name: string, col: string) => {
      const t = tables.get(name.toLowerCase());
      const i = t ? t.columns.indexOf(col.replace(/'(.)/g, "$1").toLowerCase()) : -1;
      if (!t || i < 0) return m;
      const letter = columnLetters(t.at.col + i + 1);
      return `'${t.sheet.replace(/'/g, "''")}'!$${letter}$${t.at.row + 2}:$${letter}$${t.at.row + 1 + t.rows}`;
    });
}

/**
 * A table row formula's this-row references (`[@Units]`, `[@[Price (USD)]]`,
 * `T[[#This Row],[Units]]`) as plain cells of that row (`A5`): IronCalc does
 * not resolve them. A name that is no column of the table is left as written.
 */
export function plainThisRow(formula: string, name: string | undefined, headers: readonly string[], at: { row: number; col: number }, row: number): string {
  if (!formula.includes("[@") && !/#This Row/i.test(formula)) return formula;
  const lower = headers.map((h) => h.toLowerCase());
  return expandThisRow(formula.replace(/^=/, ""), "\u0000").replace(/(?<![A-Za-z0-9_.\u00C0-\u024F\u0000])([A-Za-z0-9_.\u00C0-\u024F\u0000]+)\[\[#This Row\],\[((?:'.|[^\]'])+)\]\]/gi, (m, t: string, col: string) => {
    if (t !== "\u0000" && t.toLowerCase() !== name?.toLowerCase()) return m;
    const i = lower.indexOf(col.replace(/'(.)/g, "$1").toLowerCase());
    return i < 0 ? m : `${columnLetters(at.col + i + 1)}${row}`;
  }).replace(/\u0000/g, name ?? "");
}

function cellInputs(spec: WorkbookSpec): { name: string; cells: InputCell[] }[] {
  const plain = plainTableRefs(spec);
  return spec.sheets.map((sheet) => {
    const cells: InputCell[] = [];
    const put = (row: number, col: number, value: CellValue | undefined, formula?: string) => {
      const input = formula ? `=${plain(formula.replace(/^=/, ""))}` : inputFor(value);
      if (input !== null) cells.push({ row: row + 1, column: col + 1, input, formula: Boolean(formula) });
    };
    for (const cell of sheet.cells) {
      const at = parseCellRef(cell.ref);
      if (at) put(at.row, at.col, cell.value, cell.formula);
    }
    for (const table of sheet.tables ?? []) {
      const at = parseCellRef(table.at);
      if (!at) continue;
      table.columns.forEach((c, i) => put(at.row, at.col + i, c.header));
      table.rows.forEach((cells, r) => {
        cells.forEach((cell, i) => {
          if (cell && typeof cell === "object") put(at.row + 1 + r, at.col + i, undefined, plainThisRow(cell.formula, table.name, table.columns.map((c) => c.header), at, at.row + 2 + r));
          else put(at.row + 1 + r, at.col + i, cell);
        });
      });
      if (table.totalsRow) {
        // The engine writes the totals as structured references IronCalc does
        // not know; the same total over the plain column range gives the value.
        const first = at.row + 2;
        const last = at.row + 1 + Math.max(table.rows.length, 1);
        table.columns.forEach((c, i) => {
          const code = c.total ? TOTAL_CODE[c.total] : undefined;
          const col = columnLetters(at.col + i + 1);
          if (code) put(last, at.col + i, undefined, `SUBTOTAL(${code},${col}${first}:${col}${last})`);
        });
      }
    }
    return { name: sheet.name, cells };
  });
}

function columnLetters(column: number): string {
  let s = "";
  for (let n = column; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
}

/** IronCalc cell type codes (Excel CellType): 1 number, 2 text, 4 logical, 16 error. */
function cachedFrom(type: number, text: string): Cached | null {
  if (type === 1) {
    const n = Number(text);
    return Number.isFinite(n) ? { t: "n", v: String(n) } : null;
  }
  if (type === 2) return { t: "str", v: text };
  if (type === 4) return { t: "b", v: text.toUpperCase() === "TRUE" ? "1" : "0" };
  return null;
}

/**
 * Evaluates the spec's formulas with IronCalc. Returns null when IronCalc is not
 * installed, crashes or times out (callers keep the compiled zeros).
 */
export async function evaluateWorkbookSpec(spec: WorkbookSpec, opts: EvaluateOptions = {}): Promise<EvaluatedWorkbook | null> {
  const sheets = cellInputs(spec);
  if (!sheets.some((s) => s.cells.some((c) => c.formula))) return { values: new Map(), unevaluated: 0 };
  let dir: string | null = null;
  try {
    // A static-shaped import keeps the native module in bundlers' file traces;
    // loading the binding is safe, only evaluation runs in the child.
    await import("@ironcalc/nodejs");
    dir = await mkdtemp(join(tmpdir(), "office-evaluate-"));
    const inPath = join(dir, "in.json");
    const outPath = join(dir, "out.json");
    const names = (spec.names ?? []).map((n) => ({ name: n.name, ref: n.ref.replace(/^=/, "") }));
    await writeFile(inPath, JSON.stringify({ sheets, names }));
    await execFileAsync(
      process.execPath,
      // resolveFrom when given; else this package's own location (IronCalc is its dependency), then the cwd for bundled setups.
      ["-e", CHILD_SCRIPT, inPath, outPath, ...(opts.resolveFrom ? [join(opts.resolveFrom, "package.json")] : [fileURLToPath(import.meta.url), join(process.cwd(), "package.json")])],
      { timeout: opts.timeoutMs ?? 15_000, maxBuffer: 4 * 1024 * 1024 },
    );
    const out = JSON.parse(await readFile(outPath, "utf8")) as [number, number, number, string][][];
    const values = new Map<string, Map<string, Cached>>();
    let unevaluated = 0;
    out.forEach((cells, i) => {
      const sheetValues = new Map<string, Cached>();
      for (const [row, column, type, text] of cells) {
        const cached = cachedFrom(type, text);
        if (cached) sheetValues.set(`${columnLetters(column)}${row}`, cached);
        else unevaluated++;
      }
      values.set(sheets[i].name, sheetValues);
    });
    return { values, unevaluated };
  } catch {
    return null;
  } finally {
    if (dir) await rm(dir, { recursive: true, force: true }).catch(() => undefined);
  }
}

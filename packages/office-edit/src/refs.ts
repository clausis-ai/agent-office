// A1 references and formula rewriting: shift rows after an insert or delete,
// and rename a sheet, in formulas, defined names, ranges and chart refs.
// Strings, structured table references and function names are left alone.

export function colToNum(col: string): number {
  let n = 0;
  for (const ch of col.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n;
}

export function numToCol(n: number): string {
  let s = "";
  while (n > 0) {
    const r = (n - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

export interface CellPos {
  col: number;
  row: number;
}

export function parseRef(ref: string): CellPos | null {
  const m = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(ref.trim());
  if (!m) return null;
  return { col: colToNum(m[1]!), row: Number(m[2]) };
}

export function formatRef(p: CellPos): string {
  return `${numToCol(p.col)}${p.row}`;
}

/**
 * What happens to rows: `at` is the first affected row (1-based). An insert
 * with `grow` also stretches every range that ends on the row right above
 * `at`: the new rows join the block above them, as when a line is added
 * after the last line of a list that has a total under it.
 */
export type RowOp = { kind: "insert"; at: number; count: number; grow?: boolean } | { kind: "delete"; at: number; count: number };

/** The same op without `grow`: for parts that must not stretch (merged cells, a formula's own range). */
export function noGrow(op: RowOp): RowOp {
  return op.kind === "insert" && op.grow ? { kind: "insert", at: op.at, count: op.count } : op;
}

/** A row after the op, or null when it was deleted. */
export function mapRow(row: number, op: RowOp): number | null {
  if (op.kind === "insert") return row >= op.at ? row + op.count : row;
  const last = op.at + op.count - 1;
  if (row < op.at) return row;
  if (row > last) return row - op.count;
  return null;
}

/** A row span after the op, or null when all of it was deleted. */
export function mapSpan(a: number, b: number, op: RowOp): [number, number] | null {
  if (op.kind === "insert") {
    if (op.grow && b === op.at - 1 && a < b) return [a, b + op.count];
    return [a >= op.at ? a + op.count : a, b >= op.at ? b + op.count : b];
  }
  const last = op.at + op.count - 1;
  if (a >= op.at && b <= last) return null;
  const na = a < op.at ? a : a > last ? a - op.count : op.at;
  const nb = b < op.at ? b : b > last ? b - op.count : op.at - 1;
  return nb < na ? null : [na, nb];
}

/** A plain range (`A1`, `A1:C5`, `$A$1:$C$5`, `A:C`, `3:5`) after a row op; null when deleted. */
export function shiftRange(range: string, op: RowOp): string | null {
  const m = /^(\$?[A-Za-z]{1,3})?(\$?)(\d+)?(?::(\$?[A-Za-z]{1,3})?(\$?)(\d+)?)?$/.exec(range);
  if (!m || (!m[3] && !m[6])) return range; // column-only ranges do not move
  const r1 = Number(m[3]);
  const r2 = m[6] ? Number(m[6]) : r1;
  const isRange = range.includes(":");
  if (!isRange) {
    const r = mapRow(r1, op);
    return r === null ? null : `${m[1] ?? ""}${m[2]}${r}`;
  }
  const span = mapSpan(r1, r2, op);
  if (!span) return null;
  return `${m[1] ?? ""}${m[2]}${span[0]}:${m[4] ?? ""}${m[5]}${span[1]}`;
}

/** A space-separated list of ranges (`sqref`) after a row op; empty when every range was deleted. */
export function shiftSqref(sqref: string, op: RowOp): string {
  return sqref
    .split(/\s+/)
    .filter(Boolean)
    .map((r) => shiftRange(r, op))
    .filter((r): r is string => r !== null)
    .join(" ");
}

export function quoteSheet(name: string): string {
  return /^[A-Za-z_][\w.]*$/.test(name) && !/^[A-Za-z]{1,3}\d+$/.test(name) && !/^(R\d*C\d*|TRUE|FALSE)$/i.test(name) ? name : `'${name.replace(/'/g, "''")}'`;
}

export interface FormulaContext {
  /** Sheet the formula sits on; refs without a sheet prefix belong to it. Undefined for defined names and charts. */
  sheet?: string;
  /** Row the formula sits on. A range on its own sheet that holds this row does not grow: it is a running sum, not a total. */
  row?: number;
}

export type RefRewrite = (ref: { sheet: string | undefined; range: string }) => { sheet?: string; range: string | null };

// One reference with an optional sheet prefix. Groups: 1 quoted sheet, 2 plain sheet, 3 range.
const REF =
  /(?:'((?:[^']|'')+)'!|([A-Za-z_À-￿][\w.À-￿]*)!)?(\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?\d+:\$?\d+)(?![\w(.!À-￿])/y;

/**
 * Rewrites every reference in a formula (without the leading `=`). `rewrite`
 * gets the sheet prefix as written (unquoted) and the range; it returns the
 * new range (null for `#REF!`) and optionally a new sheet name.
 */
export function rewriteFormula(formula: string, rewrite: RefRewrite): string {
  let out = "";
  let i = 0;
  while (i < formula.length) {
    const ch = formula[i]!;
    if (ch === '"') {
      const end = stringEnd(formula, i);
      out += formula.slice(i, end);
      i = end;
      continue;
    }
    if (ch === "[") {
      const end = bracketEnd(formula, i);
      out += formula.slice(i, end);
      i = end;
      continue;
    }
    const prev = i > 0 ? formula[i - 1]! : "";
    if (!/[\w.$À-￿]/.test(prev) || ch === "'") {
      REF.lastIndex = i;
      const m = REF.exec(formula);
      if (m && !(prev === "'" && ch !== "'")) {
        const sheet = m[1] !== undefined ? m[1].replace(/''/g, "'") : m[2];
        const r = rewrite({ sheet, range: m[3]! });
        if (r.range === null) out += "#REF!";
        else {
          const newSheet = r.sheet ?? sheet;
          const written = m[0].slice(0, m[0].length - m[3]!.length);
          const prefix = newSheet === undefined ? "" : newSheet === sheet ? written : `${quoteSheet(newSheet)}!`;
          out += prefix + r.range;
        }
        i = REF.lastIndex;
        continue;
      }
    }
    // Skip a whole identifier so a ref is never found inside a name.
    const id = /^[A-Za-z_À-￿][\w.À-￿]*/.exec(formula.slice(i));
    if (id && !/[\w.$]/.test(prev)) {
      out += id[0];
      i += id[0].length;
      continue;
    }
    out += ch;
    i++;
  }
  return out;
}

function stringEnd(s: string, i: number): number {
  let j = i + 1;
  while (j < s.length) {
    if (s[j] === '"') {
      if (s[j + 1] === '"') j += 2;
      else return j + 1;
    } else j++;
  }
  return s.length;
}

function bracketEnd(s: string, i: number): number {
  let depth = 0;
  for (let j = i; j < s.length; j++) {
    if (s[j] === "'" && s[j + 1]) {
      j++;
      continue;
    }
    if (s[j] === "[") depth++;
    else if (s[j] === "]" && --depth === 0) return j + 1;
  }
  return s.length;
}

const lower = (s: string | undefined) => s?.toLowerCase();

/** Shifts the refs that point at `sheet` after a row op on it. */
export function shiftFormula(formula: string, ctx: FormulaContext, sheet: string, op: RowOp): string {
  const home = lower(ctx.sheet) === lower(sheet) && ctx.row !== undefined;
  return rewriteFormula(formula, ({ sheet: s, range }) => {
    const target = s ?? ctx.sheet;
    if (lower(target) !== lower(sheet)) return { range };
    if (home && op.kind === "insert" && op.grow && holdsRow(range, ctx.row!)) return { range: shiftRange(range, noGrow(op)) };
    return { range: shiftRange(range, op) };
  });
}

/** A range whose rows include `row`. */
function holdsRow(range: string, row: number): boolean {
  const m = /^\$?[A-Za-z]{0,3}\$?(\d+)?(?::\$?[A-Za-z]{0,3}\$?(\d+)?)?$/.exec(range);
  if (!m?.[1]) return false;
  const a = Number(m[1]);
  const b = m[2] ? Number(m[2]) : a;
  return row >= Math.min(a, b) && row <= Math.max(a, b);
}

/** Renames a sheet in every ref that names it. */
export function renameInFormula(formula: string, from: string, to: string): string {
  return rewriteFormula(formula, ({ sheet, range }) => (sheet !== undefined && lower(sheet) === lower(from) ? { sheet: to, range } : { range }));
}

/** Cells of a range (`A1:B3`) as positions; capped. */
export function rangeCells(range: string, max = 100_000): CellPos[] {
  const [a, b] = range.replace(/\$/g, "").split(":");
  const p = parseRef(a!);
  const q = parseRef(b ?? a!);
  if (!p || !q) return [];
  const out: CellPos[] = [];
  for (let row = Math.min(p.row, q.row); row <= Math.max(p.row, q.row); row++) {
    for (let col = Math.min(p.col, q.col); col <= Math.max(p.col, q.col); col++) {
      out.push({ col, row });
      if (out.length >= max) return out;
    }
  }
  return out;
}

/** Splits `'My sheet'!$A$1:$A$4` into sheet and range. */
export function splitSheetRef(ref: string): { sheet: string | undefined; range: string } {
  const m = /^(?:'((?:[^']|'')+)'|([^!]+))!(.+)$/.exec(ref.trim());
  if (!m) return { sheet: undefined, range: ref.trim() };
  return { sheet: (m[1] ?? m[2])!.replace(/''/g, "'"), range: m[3]! };
}

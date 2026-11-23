// A1 reference helpers shared by the workbook schema, the semantic checks and
// the compiler. Pure string work, no engine dependency.

export interface CellAddress {
  /** 0-based row index. */
  row: number;
  /** 0-based column index. */
  col: number;
}

export interface RangeAddress {
  start: CellAddress;
  end: CellAddress;
}

export interface QualifiedRange extends RangeAddress {
  /** Sheet name without quotes; undefined when the range is sheet-local. */
  sheet?: string;
}

/** Excel's grid limits (XFD1048576). */
export const MAX_ROWS = 1_048_576;
export const MAX_COLS = 16_384;

const CELL_RE = /^\$?([A-Z]{1,3})\$?([1-9][0-9]{0,6})$/;

export function columnToIndex(letters: string): number {
  let n = 0;
  for (const ch of letters) {
    n = n * 26 + (ch.charCodeAt(0) - 64);
  }
  return n - 1;
}

export function indexToColumn(index: number): string {
  let n = index + 1;
  let out = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

/** Parses `B3` / `$B$3`; returns null when malformed or outside the grid. */
export function parseCellRef(ref: string): CellAddress | null {
  const m = CELL_RE.exec(ref.trim().toUpperCase());
  if (!m) {
    return null;
  }
  const col = columnToIndex(m[1]);
  const row = Number(m[2]) - 1;
  if (col >= MAX_COLS || row >= MAX_ROWS) {
    return null;
  }
  return { row, col };
}

export function formatCellRef({ row, col }: CellAddress): string {
  return `${indexToColumn(col)}${row + 1}`;
}

/** Parses `A1:C9` or a single cell `B3` (a 1x1 range). Start/end are normalised. */
export function parseRangeRef(ref: string): RangeAddress | null {
  const parts = ref.split(":");
  if (parts.length > 2) {
    return null;
  }
  const a = parseCellRef(parts[0]);
  const b = parts.length === 2 ? parseCellRef(parts[1]) : a;
  if (!(a && b)) {
    return null;
  }
  return {
    start: { row: Math.min(a.row, b.row), col: Math.min(a.col, b.col) },
    end: { row: Math.max(a.row, b.row), col: Math.max(a.col, b.col) },
  };
}

/**
 * Parses `'Sales 2026'!$D$2:$D$13`, `Data!A1:B5` or a sheet-local `A1:B5`.
 * Quoted sheet names may contain spaces; `''` inside quotes is an escaped quote.
 */
export function parseQualifiedRange(ref: string): QualifiedRange | null {
  const trimmed = ref.trim();
  const bang = trimmed.lastIndexOf("!");
  if (bang === -1) {
    return parseRangeRef(trimmed);
  }
  let sheet = trimmed.slice(0, bang);
  if (sheet.startsWith("'")) {
    if (!(sheet.endsWith("'") && sheet.length >= 2)) {
      return null;
    }
    sheet = sheet.slice(1, -1).replaceAll("''", "'");
  }
  if (!sheet) {
    return null;
  }
  const range = parseRangeRef(trimmed.slice(bang + 1));
  return range ? { ...range, sheet } : null;
}

/** Quotes a sheet name for use in a formula or range when Excel requires it. */
export function quoteSheetName(name: string): string {
  return /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name)
    ? name
    : `'${name.replaceAll("'", "''")}'`;
}

export function rangeCellCount({ start, end }: RangeAddress): number {
  return (end.row - start.row + 1) * (end.col - start.col + 1);
}

export function rangesOverlap(a: RangeAddress, b: RangeAddress): boolean {
  return !(
    a.end.row < b.start.row ||
    b.end.row < a.start.row ||
    a.end.col < b.start.col ||
    b.end.col < a.start.col
  );
}

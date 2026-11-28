import type { TableSpec } from "@vatsonai/office-spec";

// Table column alignment and header fit. A figure column (money, counts,
// dates) is right-aligned by the engine, so its header is right-aligned too;
// a text column right of a figure column gets a one-level indent so its text
// does not touch the figure ("79" next to "61-90 dana"). A spec width too
// narrow for its bold header wraps the header instead of clipping it.

/** Excel filter dropdown on every table header, in character widths. */
const FILTER_BUTTON = 2;
/** Bold header glyphs run wider than the default-font character unit. */
const BOLD = 1.1;

const TEXT_FORMAT = /^@$|^"[^"]*"$/;

/** A number format that shows figures (not `@` or a literal-only text). */
export const isFigureFormat = (numFmt: string) => !TEXT_FORMAT.test(numFmt.trim());

/**
 * True when the column holds figures: it has a number format that is not text,
 * or (no format) a literal number in some row. Formula columns without a
 * format are unknown (a text IF) and count as text.
 */
const figureColumns = new WeakMap<TableSpec, Map<number, boolean>>();

/** Memoised per table: the compiler asks once per cell, and a scan of every row each time made large tables quadratic. */
export function isFigureColumn(table: TableSpec, i: number): boolean {
  let known = figureColumns.get(table);
  if (!known) figureColumns.set(table, (known = new Map()));
  const hit = known.get(i);
  if (hit !== undefined) return hit;
  const fmt = table.columns[i]?.numFmt;
  const out = fmt ? isFigureFormat(fmt) : table.rows.some((row) => typeof row[i] === "number");
  known.set(i, out);
  return out;
}

/** Text column directly right of a figure column: indented one level. */
export function needsLeadIndent(table: TableSpec, i: number): boolean {
  return i > 0 && !isFigureColumn(table, i) && isFigureColumn(table, i - 1);
}

/** Right-aligned headers sit left of the filter button (Excel draws it over the right edge). */
export const RIGHT_HEADER_INDENT = 2;

export interface HeaderFit {
  /** Column width to set (never narrower than the longest header word). */
  width: number;
  /** Header lines at that width; above 1 the header wraps. */
  lines: number;
}

/**
 * Fits a bold header into a spec-given column width. Words wrap greedily; a
 * width narrower than the longest word grows to hold it, so no word breaks.
 */
export function fitHeader(header: string, width: number, rightAligned: boolean): HeaderFit {
  const reserve = FILTER_BUTTON + (rightAligned ? RIGHT_HEADER_INDENT : 0);
  const words = header.split(/\s+/).filter(Boolean);
  const longest = Math.max(0, ...words.map((w) => w.length));
  const minWidth = Math.ceil(longest * BOLD + reserve);
  const w = Math.max(width, minWidth);
  const capacity = (w - reserve) / BOLD;
  let lines = 1;
  let used = 0;
  for (const word of words) {
    const need = used === 0 ? word.length : used + 1 + word.length;
    if (need <= capacity) {
      used = need;
    } else {
      lines += used === 0 ? 0 : 1;
      used = word.length;
    }
  }
  return { width: w, lines };
}

/** Header row height in points for `lines` lines of a `size` pt font. */
export function headerRowHeight(lines: number, size: number): number {
  return Math.ceil(lines * size * 1.25 + 4);
}

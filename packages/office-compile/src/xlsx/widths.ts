import { type CellStyle, type CellValue, parseCellRef, type SheetSpec, type TableSpec } from "@vatsonai/office-spec";
import { isFigureColumn, needsLeadIndent, RIGHT_HEADER_INDENT } from "./table-layout";

// Column width estimate for columns the spec leaves unsized, so headers and
// formatted numbers are not cut off ("####") when the file opens. Units are
// Excel character widths; values are cached 0 until recalculation, so formula
// cells get a width from their number format instead of their value.

const MIN = 8.43;
const MAX = 60;

/** Literal text inside a number format, e.g. ` Ft` in `#,##0 "Ft"`. */
function formatSuffixLength(numFmt: string | undefined): number {
  if (!numFmt) return 0;
  let n = 0;
  for (const m of numFmt.matchAll(/"([^"]*)"/g)) n += m[1].length;
  return n + (numFmt.includes("%") ? 1 : 0);
}

function valueWidth(value: CellValue | undefined, numFmt: string | undefined): number {
  if (typeof value === "string") {
    // Longest line; wrapped multi-line labels size to their widest line.
    return Math.max(...value.split("\n").map((l) => l.length));
  }
  if (typeof value === "number") {
    const digits = Math.trunc(Math.abs(value)).toString().length;
    const grouped = digits + Math.floor((digits - 1) / 3);
    const decimals = numFmt ? /\.(0+)/.exec(numFmt)?.[1].length ?? 0 : value % 1 === 0 ? 0 : 2;
    return grouped + (decimals ? decimals + 1 : 0) + (value < 0 ? 1 : 0) + formatSuffixLength(numFmt);
  }
  if (typeof value === "boolean") return 5;
  return 0;
}

/** Formula results are unknown before recalculation: assume a mid-size number. */
function formulaWidth(numFmt: string | undefined): number {
  return 11 + formatSuffixLength(numFmt);
}

const toWidth = (chars: number) => Math.min(MAX, Math.max(MIN, Math.ceil(chars * 1.1 + 1)));

/**
 * Width the literal cells of table column `i` need (formula results are
 * unknown, so they do not count). Every table cell has a filled neighbour, so
 * text wider than its column is cut at the edge: a spec width below this is
 * raised to it ("Gdańskie Przedsiębiorstwo Budowlane S.A." in a width-34
 * column). 0 when the column has no literal cell.
 */
export function tableDataWidth(table: TableSpec, i: number): number {
  const numFmt = table.columns[i]?.numFmt;
  let chars = 0;
  for (const row of table.rows) {
    const cell = row[i];
    if (cell === undefined || cell === null || typeof cell === "object") continue;
    chars = Math.max(chars, valueWidth(cell, numFmt));
  }
  if (!chars) return 0;
  return toWidth(chars + (needsLeadIndent(table, i) ? 1 : 0));
}

export function estimateColumnWidths(sheet: SheetSpec, named: ReadonlyMap<string, CellStyle>): Map<number, number> {
  const chars = new Map<number, number>();
  const bump = (col: number, w: number) => chars.set(col, Math.max(chars.get(col) ?? 0, w));

  // Cells that span merges or carry long titles should not widen a column.
  const merged = new Set<string>();
  for (const m of sheet.merges ?? []) merged.add(m.split(":")[0].replaceAll("$", "").toUpperCase());

  for (const cell of sheet.cells) {
    const at = parseCellRef(cell.ref);
    if (!at || merged.has(cell.ref.replaceAll("$", "").toUpperCase())) continue;
    const style = typeof cell.style === "string" ? named.get(cell.style) : cell.style;
    if (style?.wrap) continue;
    // A title (large text alone in its row) runs over the empty cells to its right.
    if (typeof cell.value === "string" && (style?.fontSize ?? 0) >= 13 && sheet.cells.every((o) => o === cell || parseCellRef(o.ref)?.row !== at.row)) continue;
    const scale = style?.fontSize ? style.fontSize / 10 : 1;
    const w = cell.formula ? formulaWidth(style?.numFmt) : valueWidth(cell.value, style?.numFmt) * scale;
    // A long text in the last used column of its row overflows into empty cells: cap its pull.
    bump(at.col, typeof cell.value === "string" && w > 40 ? 40 : w);
  }
  for (const t of sheet.tables ?? []) {
    const at = parseCellRef(t.at);
    if (!at) continue;
    t.columns.forEach((c, i) => {
      // Header text + room for the filter button (+ the right indent of a figure header).
      bump(at.col + i, c.header.length + 3 + (isFigureColumn(t, i) ? RIGHT_HEADER_INDENT : 0));
      for (const row of t.rows) {
        const cell = row[i];
        bump(at.col + i, cell && typeof cell === "object" ? formulaWidth(c.numFmt) : valueWidth(cell, c.numFmt));
      }
    });
  }

  const widths = new Map<number, number>();
  for (const [col, n] of chars) {
    if (n > 0) widths.set(col, toWidth(n));
  }
  return widths;
}

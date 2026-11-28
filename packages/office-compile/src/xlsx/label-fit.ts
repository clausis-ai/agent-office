import { type CellStyle, formatCellRef, parseCellRef, parseRangeRef, type SheetSpec } from "@vatsonai/office-spec";
import { BOLD_WIDTH, textWidth } from "../pptx/layout";
import { resolveStyle } from "./styles";

// Text cells outside tables (labels such as "Flag threshold (variance % above
// this is flagged)" next to their input) are clipped at the column edge when
// the cell to their right holds something; an empty neighbour lets the text
// run on. Table columns are already raised to their longest cell
// (`tableDataWidth`); this does the same for those labels: the column grows
// to the text, up to `LABEL_MAX_WIDTH`, and a label still too long for that
// wraps onto more lines in a taller row.

/** Widest a column grows for a label, in Excel character widths. */
export const LABEL_MAX_WIDTH = 50;
const MIN_WIDTH = 8.43;

export interface LabelFit {
  /** Columns to widen (0-based, as `parseCellRef` gives them) and their new width. */
  widths: Map<number, number>;
  /** Cells (normalised ref) to wrap, with the line count they need. */
  wrap: Map<string, number>;
}

/**
 * Column width (Excel character units: the default font's digit width) that
 * holds `text` at `fontPt`, measured per glyph (`textWidth`, Arial-class
 * widths) instead of the flat 1.1 units per character the unsized-column
 * estimate uses: at that rate a 50-character label asked for 56 units and
 * LibreOffice set it in 40. One unit of cell padding is added.
 */
export function labelWidth(text: string, fontPt: number, bold: boolean, basePt: number): number {
  const digit = 0.556 * basePt;
  return Math.ceil((textWidth(text, fontPt) * 72 * (bold ? BOLD_WIDTH : 1)) / digit + 1);
}

/** Greedy word wrap: lines `text` needs at `chars` characters per line. */
export function wrapLines(text: string, chars: number): number {
  let lines = 0;
  for (const para of text.split("\n")) {
    let used = 0;
    lines++;
    for (const word of para.split(/\s+/).filter(Boolean)) {
      const need = used === 0 ? word.length : used + 1 + word.length;
      if (need <= chars) used = need;
      else {
        lines += used === 0 ? Math.ceil(word.length / chars) - 1 : Math.ceil(word.length / chars);
        used = word.length % chars || chars;
      }
    }
  }
  return lines;
}

/**
 * Widths and wraps that keep every text cell outside tables whole when the cell
 * to its right is filled (a value, a formula, a table or a merge). `widths` are
 * the column widths already set (0-based column -> character width).
 */
export function fitLabels(sheet: SheetSpec, named: ReadonlyMap<string, CellStyle>, widths: ReadonlyMap<number, number>, baseSize = 10): LabelFit {
  const filled = new Set<string>();
  for (const c of sheet.cells) {
    if (c.formula || (c.value !== undefined && c.value !== null && c.value !== "")) filled.add(norm(c.ref));
  }
  const ranges = [...(sheet.merges ?? []).map((m) => parseRangeRef(m)), ...(sheet.tables ?? []).map((t) => tableBox(t))].filter(
    (r): r is NonNullable<typeof r> => Boolean(r),
  );
  const occupied = (row: number, col: number) =>
    filled.has(formatCellRef({ row, col })) || ranges.some((r) => row >= r.start.row && row <= r.end.row && col >= r.start.col && col <= r.end.col);
  const mergeStarts = new Set((sheet.merges ?? []).map((m) => norm(m.split(":")[0])));
  const hidden = new Set((sheet.columns ?? []).filter((c) => c.hidden).map((c) => parseCellRef(`${c.col}1`)?.col));

  const out: LabelFit = { widths: new Map(), wrap: new Map() };
  const width = (col: number) => out.widths.get(col) ?? widths.get(col) ?? MIN_WIDTH;
  const labels = sheet.cells.filter((c) => typeof c.value === "string" && c.value.trim() && !c.formula && !mergeStarts.has(norm(c.ref)));
  const sized = labels.flatMap((c) => {
    const at = parseCellRef(c.ref);
    const style = resolveStyle(c.role, c.style, named);
    if (!at || hidden.has(at.col) || style.wrap || !occupied(at.row, at.col + 1)) return [];
    return [{ ref: norm(c.ref), at, text: c.value as string, pt: style.fontSize ?? baseSize, bold: Boolean(style.bold) }];
  });
  // Widen first (every label of a column at once), then wrap what is still too long.
  for (const l of sized) {
    const need = labelWidth(l.text, l.pt, l.bold, baseSize);
    if (need > width(l.at.col)) out.widths.set(l.at.col, Math.min(LABEL_MAX_WIDTH, Math.max(need, width(l.at.col))));
  }
  for (const l of sized) {
    // Characters per line at the label's average glyph width.
    const perChar = (labelWidth(l.text, l.pt, l.bold, baseSize) - 1) / Math.max(1, l.text.length);
    const lines = wrapLines(l.text, Math.max(1, Math.floor((width(l.at.col) - 1) / perChar)));
    if (lines > 1) out.wrap.set(l.ref, lines);
  }
  for (const [col, w] of out.widths) if (w <= (widths.get(col) ?? MIN_WIDTH)) out.widths.delete(col);
  return out;
}

const norm = (ref: string) => ref.replaceAll("$", "").toUpperCase();

function tableBox(t: NonNullable<SheetSpec["tables"]>[number]) {
  const at = parseCellRef(t.at);
  if (!at) return null;
  const rows = Math.max(t.rows.length, 1) + (t.totalsRow ? 1 : 0);
  return { start: at, end: { row: at.row + rows, col: at.col + t.columns.length - 1 } };
}

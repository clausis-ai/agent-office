import { parseRef, rewriteFormula } from "../refs";
import type { Book, SheetInfo } from "./book";

// Rows added right under the last line of a block: Excel grows a range only
// when the insert lands inside it, so SUM(B3:B6) would stay SUM(B3:B6) after
// a line goes in at row 7, and the total would silently leave it out. When
// the row under the insert is a total of the block (or the block is a table),
// the insert joins the block: ranges that end just above it grow. Otherwise
// the formulas whose ranges stop just above the new rows are named, so the
// model can decide.

/** Functions that add up a block of lines; such a formula right under the block is its total. */
const AGGREGATE = /\b(?:SUM|SUBTOTAL|AGGREGATE|AVERAGE|AVERAGEA|COUNT|COUNTA|MIN|MAX|PRODUCT|MEDIAN)\s*\(/i;

const RANGE = /^\$?[A-Za-z]{1,3}\$?(\d+):\$?[A-Za-z]{1,3}\$?(\d+)$/;

/** A range that ends on row `end` and starts above it. */
function endsAt(range: string, end: number): { start: number } | null {
  const m = RANGE.exec(range);
  if (!m) return null;
  const a = Math.min(Number(m[1]), Number(m[2]));
  const b = Math.max(Number(m[1]), Number(m[2]));
  return b === end && a < end ? { start: a } : null;
}

const lower = (s: string) => s.toLowerCase();

/**
 * True when rows inserted at `at` on `sheet` extend the block above them:
 * row `at` holds a total (SUM and the like) over a range of its own sheet
 * that ends on row `at - 1`, or a table without a totals row ends there.
 */
export function insertJoinsBlock(book: Book, sheet: SheetInfo, at: number): boolean {
  const last = at - 1;
  if (last < 2) return false;
  for (const c of book.cells(sheet)) {
    if (!c.formula || parseRef(c.ref)?.row !== at || !AGGREGATE.test(c.formula)) continue;
    let hit = false;
    rewriteFormula(c.formula, ({ sheet: written, range }) => {
      if ((written === undefined || lower(written) === lower(sheet.name)) && endsAt(range, last)) hit = true;
      return { range };
    });
    if (hit) return true;
  }
  for (const t of book.pkg.related(sheet.part, "table")) {
    const xml = book.pkg.need(t.name);
    const tag = /<(?:\w+:)?table\b[^>]*>/.exec(xml)?.[0] ?? "";
    const ref = /\bref="([^"]+)"/.exec(tag)?.[1];
    const totals = /\btotalsRowCount="([1-9])"/.test(tag);
    if (ref && !totals && endsAt(ref, last)) return true;
  }
  return false;
}

/**
 * After rows `at..at+count-1` went in on `sheet` without joining the block
 * above: every formula, on any sheet, with a range on `sheet` that still ends
 * on row `at - 1`. A running sum (a range on its own sheet that holds the
 * formula's own row) is left out.
 */
export function rangesEndingAbove(book: Book, sheet: SheetInfo, at: number, count: number): string[] {
  const last = at - 1;
  if (last < 2) return [];
  const out: string[] = [];
  for (const s of book.sheets()) {
    const own = lower(s.name) === lower(sheet.name);
    for (const c of book.cells(s)) {
      if (!c.formula) continue;
      const row = parseRef(c.ref)?.row ?? 0;
      if (own && row >= at && row < at + count) continue;
      let hit = false;
      rewriteFormula(c.formula, ({ sheet: written, range }) => {
        if (lower(written ?? s.name) !== lower(sheet.name)) return { range };
        const span = endsAt(range, last);
        if (span && !(own && row >= span.start && row <= last)) hit = true;
        return { range };
      });
      if (hit) out.push(`${own ? "" : `'${s.name}'!`}${c.ref} =${c.formula}`);
    }
  }
  return out;
}

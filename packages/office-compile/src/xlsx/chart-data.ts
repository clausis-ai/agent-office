import { countPlaceholders, parseCellRef, parseQualifiedRange, type SheetSpec, type WorkbookSpec } from "@vatsonai/office-spec";
import JSZip from "jszip";
import type { ReviewFinding } from "../review/deck-review";
import { totalLabel } from "./compile";

// Charts that show nothing. A chart over empty input cells (or formulas that
// all come to 0) draws an empty frame with a 0..12 axis: judges called the
// budget-vs-actual chart "ugly, empty". Two checks:
// - in the spec: every series range covers only empty literal cells;
// - in the file, once formula results are cached: every series' cached
//   points are missing or 0.
// Both are errors, except for a chart that waits for data: the workbook holds
// [[placeholders]] and the chart's cells hold no typed figure (inputs still to
// come, formulas over them). That chart is right as it is: no finding, and
// the compiler writes a placeholder note under the sheet so the reader
// knows it fills in. Charts that chart a totals row or a header get a warning.

const NUM_REF_RE = /<c:val>[\s\S]*?<c:numCache>([\s\S]*?)<\/c:numCache>[\s\S]*?<\/c:val>/g;

const noDataMessage = (title: string | undefined) =>
  `Chart${title ? ` "${title}"` : ""} has no data: every series is empty or zero. Fill the cells it charts, or drop the chart`;

/** Chart parts in order (chart1, chart2, ...): the engine numbers them in sheet and insertion order. */
export async function chartCachedSeries(bytes: Uint8Array): Promise<number[][][]> {
  const zip = await JSZip.loadAsync(bytes);
  const parts = Object.keys(zip.files)
    .filter((p) => /^xl\/charts\/chart\d+\.xml$/.test(p))
    .sort((a, b) => Number(/(\d+)\.xml$/.exec(a)![1]) - Number(/(\d+)\.xml$/.exec(b)![1]));
  const out: number[][][] = [];
  for (const part of parts) {
    const xml = (await zip.file(part)?.async("string")) ?? "";
    out.push([...xml.matchAll(NUM_REF_RE)].map((m) => [...m[1].matchAll(/<c:pt idx="\d+"[^>]*><c:v>([^<]*)<\/c:v><\/c:pt>/g)].map((p) => Number(p[1]))));
  }
  return out;
}

/** Values in a range of a sheet: plain cells and table body cells ("formula" for a formula). */
function rangeValues(sheet: SheetSpec, ref: string): unknown[] | null {
  const q = parseQualifiedRange(ref);
  if (!q) return null;
  const inside = (row: number, col: number) => row >= q.start.row && row <= q.end.row && col >= q.start.col && col <= q.end.col;
  const out: unknown[] = [];
  for (const c of sheet.cells) {
    const a = parseCellRef(c.ref);
    if (a && inside(a.row, a.col)) out.push(c.formula ? "formula" : c.value);
  }
  for (const t of sheet.tables ?? []) {
    const at = parseCellRef(t.at);
    if (!at) continue;
    t.rows.forEach((row, r) => row.forEach((v, k) => inside(at.row + 1 + r, at.col + k) && out.push(v && typeof v === "object" ? "formula" : v)));
  }
  return out;
}

/** Paths (`sheets[i].charts[k]`) of the charts that wait for data: placeholders in the workbook, no typed figure in the chart's cells. */
export function pendingCharts(spec: WorkbookSpec): Set<string> {
  const out = new Set<string>();
  if (countPlaceholders(spec.sheets) === 0) return out;
  const byName = new Map(spec.sheets.map((s) => [s.name.toLowerCase(), s]));
  spec.sheets.forEach((sheet, si) =>
    (sheet.charts ?? []).forEach((chart, ki) => {
      const values = chart.series.flatMap((s) => {
        const q = parseQualifiedRange(s.values);
        const target = q?.sheet ? byName.get(q.sheet.toLowerCase()) : sheet;
        return (target && rangeValues(target, s.values)) ?? [1];
      });
      if (!values.some((v) => typeof v === "number" && v !== 0)) out.add(`sheets[${si}].charts[${ki}]`);
    }),
  );
  return out;
}

/** The note the compiler writes under a sheet for a chart that waits for data. */
export function waitingNote(title: string | undefined, n: number): string {
  return `[[${title ?? `Chart ${n}`}: the chart fills in once the inputs are entered]]`;
}

/** The spec with a placeholder note under each sheet whose charts wait for data. */
export function withWaitingNotes(spec: WorkbookSpec): WorkbookSpec {
  const pending = pendingCharts(spec);
  if (pending.size === 0) return spec;
  return {
    ...spec,
    sheets: spec.sheets.map((sheet, si) => {
      const notes = (sheet.charts ?? []).flatMap((c, ki) => (pending.has(`sheets[${si}].charts[${ki}]`) ? [waitingNote(c.title, ki + 1)] : [])).filter((n) => !sheet.notes?.includes(n));
      // A sheet holds at most six notes.
      return notes.length ? { ...sheet, notes: [...(sheet.notes ?? []), ...notes].slice(0, 6) } : sheet;
    }),
  };
}

const empty = (series: number[][]) => series.every((pts) => pts.every((v) => !Number.isFinite(v) || v === 0));

/** Error per chart whose cached series hold no non-zero number. Only meaningful once formula results are cached. */
export async function emptyChartFindings(spec: WorkbookSpec, bytes: Uint8Array): Promise<ReviewFinding[]> {
  const cached = await chartCachedSeries(bytes);
  const pending = pendingCharts(spec);
  const out: ReviewFinding[] = [];
  let k = 0;
  spec.sheets.forEach((sheet, si) =>
    (sheet.charts ?? []).forEach((chart, ki) => {
      const series = cached[k++];
      const path = `sheets[${si}].charts[${ki}]`;
      if (series && series.length > 0 && empty(series)) {
        if (!pending.has(path)) out.push({ rule: "W8", path, severity: "error", message: noDataMessage(chart.title), source: "render", fixable: true });
      }
    }),
  );
  return out;
}

/** Spec-only chart checks: series over empty literal cells (error), a totals row or header in the charted range (warning). */
export function reviewChartData(spec: WorkbookSpec): ReviewFinding[] {
  const out: ReviewFinding[] = [];
  const byName = new Map(spec.sheets.map((s) => [s.name.toLowerCase(), s]));
  const total = totalLabel(spec.locale).toLowerCase();
  const pending = pendingCharts(spec);
  const cellsIn = (ref: string, own: string) => {
    const q = parseQualifiedRange(ref);
    const sheet = q && byName.get((q.sheet ?? own).toLowerCase());
    if (!q || !sheet) return null;
    // A table body counts as data: only plain cells are judged here.
    if (sheet.tables?.length) return null;
    return sheet.cells.filter((c) => {
      const a = parseCellRef(c.ref);
      return a && a.row >= q.start.row && a.row <= q.end.row && a.col >= q.start.col && a.col <= q.end.col;
    });
  };
  spec.sheets.forEach((sheet, si) =>
    (sheet.charts ?? []).forEach((chart, ki) => {
      const path = `sheets[${si}].charts[${ki}]`;
      const series = chart.series.map((s) => cellsIn(s.values, sheet.name));
      if (series.every((cells) => cells?.every((c) => !c.formula && (c.value === undefined || c.value === null || c.value === "" || c.value === 0)))) {
        if (pending.has(path)) return;
        out.push({ rule: "W8", path, severity: "error", message: noDataMessage(chart.title), source: "machine", fixable: true });
        return;
      }
      const labels = chart.categories ? cellsIn(chart.categories, sheet.name) : null;
      // A series that is a whole total row over time (closing cash, net cash flow) is a fine chart;
      // a total or header among the lines it sums makes one bar dwarf the rest.
      const summing = (c: { role?: string }) => c.role === "total" || c.role === "header";
      const totals =
        (labels ?? []).some((c) => typeof c.value === "string" && c.value.trim().toLowerCase() === total) ||
        series.some((cells) => (cells ?? []).some(summing) && !(cells ?? []).every((c) => c.role === "total"));
      if (totals) {
        out.push({ rule: "W8", path, severity: "warning", message: "Chart includes a totals or header row, so one bar dwarfs the rest; chart the lines only", source: "machine", fixable: true });
      }
    }),
  );
  return out;
}

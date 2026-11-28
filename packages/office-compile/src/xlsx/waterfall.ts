import {
  indexToColumn,
  parseCellRef,
  parseQualifiedRange,
  parseRangeRef,
  quoteSheetName,
  type SheetSpec,
  type WorkbookChartSpec,
  type WorkbookSpec,
} from "@vatsonai/office-spec";

// Waterfall charts as stacked columns. Excel's own waterfall type lives in a
// chart-extension part that LibreOffice cannot draw, so a waterfall is
// written as four stacked series: an invisible base, the start and total
// bars, the rises and the falls. Their values are formulas in hidden helper
// columns to the right of the sheet, so they follow the data. The cumulative
// line is assumed to stay at or above zero.

/** Name of the invisible base series; the compiler gives it no fill and the post-pass drops its legend entry. */
export const WATERFALL_BASE = "⁣";

const LABELS: Record<string, [string, string, string]> = {
  hu: ["Összesen", "Növekedés", "Csökkenés"],
  de: ["Summe", "Anstieg", "Rückgang"],
  cs: ["Celkem", "Nárůst", "Pokles"],
  pl: ["Suma", "Wzrost", "Spadek"],
};

function usedLastCol(sheet: SheetSpec): number {
  let last = 0;
  for (const c of sheet.cells) last = Math.max(last, parseCellRef(c.ref)?.col ?? 0);
  for (const t of sheet.tables ?? []) last = Math.max(last, (parseCellRef(t.at)?.col ?? 0) + t.columns.length - 1);
  for (const m of sheet.merges ?? []) last = Math.max(last, parseRangeRef(m)?.end.col ?? 0);
  for (const ch of sheet.charts ?? []) last = Math.max(last, (parseCellRef(ch.anchor)?.col ?? 0) + (ch.widthCols ?? 8));
  return last;
}

/** Turns every waterfall chart into a stacked column chart over helper formulas. Idempotent. */
export function expandWaterfalls(spec: WorkbookSpec): WorkbookSpec {
  if (!spec.sheets.some((s) => s.charts?.some((c) => c.type === "waterfall"))) return spec;
  const [totalName, upName, downName] = LABELS[spec.locale.slice(0, 2).toLowerCase()] ?? ["Total", "Increase", "Decrease"];
  return {
    ...spec,
    sheets: spec.sheets.map((sheet) => {
      if (!sheet.charts?.some((c) => c.type === "waterfall")) return sheet;
      const cells = [...sheet.cells];
      const columns = [...(sheet.columns ?? [])];
      let nextCol = usedLastCol(sheet) + 2;
      const charts = sheet.charts.map((chart): WorkbookChartSpec => {
        if (chart.type !== "waterfall") return chart;
        const q = parseQualifiedRange(chart.series[0]!.values)!;
        const dataSheet = q.sheet ?? sheet.name;
        const prefix = dataSheet.toLowerCase() === sheet.name.toLowerCase() ? "" : `${quoteSheetName(dataSheet)}!`;
        const vertical = q.start.col === q.end.col;
        const n = vertical ? q.end.row - q.start.row + 1 : q.end.col - q.start.col + 1;
        const at = (i: number) => (vertical ? { row: q.start.row + i, col: q.start.col } : { row: q.start.row, col: q.start.col + i });
        const abs = (a: { row: number; col: number }) => `$${indexToColumn(a.col)}$${a.row + 1}`;
        const v = (i: number) => `${prefix}${abs(at(i))}`;
        const upTo = (i: number) => `SUM(${prefix}${abs(at(0))}:${abs(at(i))})`;
        const first = nextCol;
        nextCol += 5;
        const col = (k: number) => indexToColumn(first + k);
        ["Base", totalName, upName, downName].forEach((h, k) => cells.push({ ref: `${col(k)}1`, value: h }));
        for (let i = 0; i < n; i++) {
          const row = i + 2;
          const total = i === 0 || (chart.totalLast === true && i === n - 1);
          cells.push({ ref: `${col(0)}${row}`, ...(total ? { value: 0 } : { formula: `MIN(${upTo(i - 1)},${upTo(i)})` }) });
          cells.push({ ref: `${col(1)}${row}`, ...(total ? { formula: v(i) } : { value: 0 }) });
          cells.push({ ref: `${col(2)}${row}`, ...(total ? { value: 0 } : { formula: `MAX(${v(i)},0)` }) });
          cells.push({ ref: `${col(3)}${row}`, ...(total ? { value: 0 } : { formula: `MAX(-${v(i)},0)` }) });
        }
        for (let k = 0; k < 4; k++) columns.push({ col: col(k), hidden: true });
        const range = (k: number) => `${quoteSheetName(sheet.name)}!$${col(k)}$2:$${col(k)}$${n + 1}`;
        return {
          ...chart,
          type: "column",
          stacked: true,
          series: [
            { name: WATERFALL_BASE, values: range(0) },
            { name: totalName, values: range(1), color: "4B5563" },
            { name: upName, values: range(2), color: chart.series[0]!.color ?? "2E7D32" },
            { name: downName, values: range(3), color: "C62828" },
          ],
          legend: chart.legend ?? "bottom",
        };
      });
      return { ...sheet, cells, columns, charts };
    }),
  };
}

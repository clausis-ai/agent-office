import { formatCellRef, parseQualifiedRange } from "@vatsonai/office-spec";
import JSZip from "jszip";
import { decodeXml, sheetParts, zeroBaseValueAxis } from "./post-pass";

// The engine writes a chart series' number cache from the cell values it knows,
// so a series over formula cells gets an empty or partial `<c:numCache>`. Excel refreshes
// it on open, but viewers that draw charts from the cache (grid viewers,
// previews) show an empty frame. Once the formula cells carry real cached
// values (LibreOffice recalc or the IronCalc evaluation), this pass copies them
// into every number cache that lacks them. Run it only then: before that a
// formula cell's cached value is the compiler's placeholder 0 (a flat chart).

const CELL_RE = /<(?:\w+:)?c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?c>)/g;
const NUM_REF_RE = /<c:numRef><c:f>([^<]*)<\/c:f><c:numCache>([\s\S]*?)<\/c:numCache><\/c:numRef>/g;

/** Numeric cached values per cell ref (`t` absent or "n" only). */
function numericCells(xml: string): Map<string, string> {
  const out = new Map<string, string>();
  for (const m of xml.matchAll(CELL_RE)) {
    const type = /\bt="([^"]*)"/.exec(m[1])?.[1] ?? "n";
    if (type !== "n" || !m[2]) continue;
    const ref = /\br="([^"]*)"/.exec(m[1])?.[1];
    const v = /<(?:\w+:)?v>([^<]*)<\/(?:\w+:)?v>/.exec(m[2])?.[1];
    if (ref && v !== undefined && v !== "" && Number.isFinite(Number(v))) out.set(ref, v);
  }
  return out;
}

/** Adds the missing points to every chart part's number caches; counts the series it filled. */
export async function fillChartCaches(bytes: Uint8Array): Promise<{ bytes: Uint8Array; filled: number }> {
  const zip = await JSZip.loadAsync(bytes);
  const charts = Object.keys(zip.files).filter((p) => /^xl\/charts\/chart\d+\.xml$/.test(p));
  if (charts.length === 0) return { bytes, filled: 0 };

  const parts = await sheetParts(zip);
  const cellsBySheet = new Map<string, Map<string, string>>();
  const cellsOf = async (sheet: string) => {
    let cells = cellsBySheet.get(sheet);
    if (!cells) {
      const part = parts.get(sheet);
      cells = numericCells(part ? ((await zip.file(part)?.async("string")) ?? "") : "");
      cellsBySheet.set(sheet, cells);
    }
    return cells;
  };

  let filled = 0;
  for (const path of charts) {
    const xml = (await zip.file(path)?.async("string")) ?? "";
    const replacements: [string, string][] = [];
    for (const m of xml.matchAll(NUM_REF_RE)) {
      const [whole, formula, cache] = m;
      const range = parseQualifiedRange(decodeXml(formula).replaceAll("$", ""));
      if (!(range && "sheet" in range && range.sheet)) continue;
      // The engine caches the cells it knew (numbers, text as 0) and skips
      // formula cells: keep its points, add the missing ones from the cells.
      const points = new Map<number, string>();
      for (const pt of cache.matchAll(/<c:pt idx="(\d+)"[^>]*><c:v>([^<]*)<\/c:v><\/c:pt>/g)) points.set(Number(pt[1]), pt[2]);
      const cells = await cellsOf(range.sheet);
      let idx = 0;
      let added = 0;
      for (let row = range.start.row; row <= range.end.row; row++) {
        for (let col = range.start.col; col <= range.end.col; col++, idx++) {
          const v = cells.get(formatCellRef({ row, col }));
          if (v !== undefined && !points.has(idx)) {
            points.set(idx, v);
            added++;
          }
        }
      }
      if (added === 0) continue;
      const formatCode = /<c:formatCode>[\s\S]*?<\/c:formatCode>/.exec(cache)?.[0] ?? "<c:formatCode>General</c:formatCode>";
      const pts = [...points].sort(([a], [b]) => a - b).map(([i, v]) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`);
      const filledCache = `${formatCode}<c:ptCount val="${idx}"/>${pts.join("")}`;
      replacements.push([whole, `<c:numRef><c:f>${formula}</c:f><c:numCache>${filledCache}</c:numCache></c:numRef>`]);
      filled++;
    }
    if (replacements.length === 0) continue;
    let next = xml;
    for (const [from, to] of replacements) next = next.replace(from, () => to);
    // With every point known, a bar or area chart can now get its 0 baseline.
    zip.file(path, zeroBaseValueAxis(next));
  }
  if (filled === 0) return { bytes, filled: 0 };
  const out = await zip.generateAsync({ type: "uint8array", compression: "DEFLATE", compressionOptions: { level: 6 } });
  return { bytes: out, filled };
}

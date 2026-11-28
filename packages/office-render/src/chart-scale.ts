import JSZip from "jszip";
import { decodeXml, resolveTarget } from "./xml";

/**
 * Line charts whose data fills only a sliver of the value axis.
 *
 * A line chart is read by its slope, so an axis forced down to 0 under data that
 * moves from 142 to 184 draws a nearly flat line in the top quarter of the plot.
 * Bars and areas are read by their length from the baseline and must start at 0,
 * so only `<c:lineChart>` plots are judged.
 */
export interface FlatLineChart {
  part: string;
  dataMin: number;
  dataMax: number;
  /** The axis minimum the chart draws: `<c:min>`, or the auto minimum Office picks when it is absent. */
  axisMin: number;
  /** (dataMax - dataMin) / (dataMax - axisMin): the share of the axis span the data moves through. */
  fill: number;
}

/** Below this share of the axis span a line chart reads as flat. */
export const FLAT_LINE_FILL = 0.4;

const CHART_PART = /^(xl\/charts|ppt\/charts|ppt\/slides\/charts)\/chart\d+\.xml$/;

/**
 * Office's auto minimum for all-positive data: 0, unless the smallest value is
 * above 5/6 of the largest (then the axis starts near the data on its own).
 */
function autoAxisMin(dataMin: number, dataMax: number): number | null {
  return dataMin > (dataMax * 5) / 6 ? null : 0;
}

/** Judges one chart part; null when it holds no line plot or the line is not flat. */
export function flatLineChart(part: string, xml: string): FlatLineChart | null {
  const plot = xml.match(/<c:lineChart>([\s\S]*?)<\/c:lineChart>/)?.[1];
  if (!plot) return null;
  const values: number[] = [];
  for (const val of plot.matchAll(/<c:val>([\s\S]*?)<\/c:val>/g)) {
    for (const v of (val[1] ?? "").matchAll(/<c:v>([^<]*)<\/c:v>/g)) {
      const n = Number(v[1]);
      if (Number.isFinite(n)) values.push(n);
    }
  }
  if (values.length < 2) return null;
  const dataMin = Math.min(...values);
  const dataMax = Math.max(...values);
  // Data at or below 0 needs the 0 line on the axis; a constant series has no slope to show.
  if (dataMin <= 0 || dataMax === dataMin) return null;
  const valAx = xml.match(/<c:valAx>([\s\S]*?)<\/c:valAx>/)?.[1] ?? "";
  const explicit = valAx.match(/<c:min val="([^"]+)"\s*\/>/)?.[1];
  const axisMin = explicit !== undefined ? Number(explicit) : autoAxisMin(dataMin, dataMax);
  if (axisMin === null || !Number.isFinite(axisMin)) return null;
  const fill = (dataMax - dataMin) / (dataMax - axisMin);
  return fill < FLAT_LINE_FILL ? { part, dataMin, dataMax, axisMin, fill: Math.round(fill * 100) / 100 } : null;
}

/** Every flat line chart in an .xlsx or .pptx package. */
export async function flatLineCharts(bytes: Uint8Array): Promise<FlatLineChart[]> {
  const zip = await JSZip.loadAsync(bytes);
  const out: FlatLineChart[] = [];
  for (const path of Object.keys(zip.files).filter((p) => CHART_PART.test(p)).sort()) {
    const flat = flatLineChart(path, await zip.file(path)!.async("string"));
    if (flat) out.push(flat);
  }
  return out;
}

/**
 * Pie and doughnut charts whose legend floats far from the pie.
 *
 * A round plot keeps its aspect, so in a wide chart frame Office and LibreOffice
 * centre the pie in whatever the right-hand legend leaves and pin the legend to
 * the frame's right edge: on a full-width chart slide that put the legend about
 * 3 in from the pie, where it reads as a separate element. Judged from the
 * package alone (frame size, legend font, category labels), not the render.
 */
export interface DetachedPieLegend {
  slide: string;
  chart: string;
  /** Estimated space between the pie's right edge and the legend, in inches. */
  gapIn: number;
}

/** Above this the legend no longer reads as the pie's key. */
export const PIE_LEGEND_MAX_GAP_IN = 1;

const EMU_PER_IN = 914_400;
/** Running-text average advance of an Arial-class glyph, in em. */
const LABEL_EM = 0.5;
/** Legend swatch, its spacing and the legend's own padding. */
const LEGEND_KEY_IN = 0.35;
/** Share of the frame height the pie takes (LibreOffice keeps a margin round the plot). */
const PIE_HEIGHT_SHARE = 0.92;

/**
 * Gap between the pie and its right-hand legend in a frame of `cxIn` x `cyIn`;
 * null when the chart is not a round plot with a right legend at Office's layout.
 */
export function pieLegendGap(xml: string, cxIn: number, cyIn: number): number | null {
  const plot = xml.match(/<c:(pieChart|doughnutChart|pie3DChart)>([\s\S]*?)<\/c:\1>/)?.[2];
  if (!plot) return null;
  const legend = xml.match(/<c:legend>([\s\S]*?)<\/c:legend>/)?.[1];
  // No legend, or one placed by hand (manualLayout), or above/below the plot: nothing to judge.
  if (!legend || /<c:manualLayout\b/.test(legend) || !/<c:legendPos val="r"\s*\/>/.test(legend)) return null;
  if (/<c:plotArea><c:layout><c:manualLayout\b/.test(xml)) return null;
  const pt = Number(legend.match(/<a:defRPr[^>]*\bsz="(\d+)"/)?.[1] ?? 1000) / 100;
  const cat = plot.match(/<c:cat>([\s\S]*?)<\/c:cat>/)?.[1] ?? "";
  const labels = [...cat.matchAll(/<c:v>([^<]*)<\/c:v>/g)].map((m) => decodeXml(m[1] ?? ""));
  const legendW = Math.max(0, ...labels.map((l) => (l.length * LABEL_EM * pt) / 72)) + LEGEND_KEY_IN;
  const pie = Math.min(cyIn * PIE_HEIGHT_SHARE, cxIn - legendW);
  return Math.max(0, (cxIn - legendW - pie) / 2);
}

/** Every pie or doughnut in a .pptx whose right-hand legend sits more than `PIE_LEGEND_MAX_GAP_IN` from it. */
export async function detachedPieLegends(bytes: Uint8Array): Promise<DetachedPieLegend[]> {
  const zip = await JSZip.loadAsync(bytes);
  const out: DetachedPieLegend[] = [];
  const slides = Object.keys(zip.files)
    .filter((p) => /^ppt\/slides\/slide\d+\.xml$/.test(p))
    .sort((a, b) => Number(a.match(/\d+/)?.[0]) - Number(b.match(/\d+/)?.[0]));
  for (const slide of slides) {
    const xml = await zip.file(slide)!.async("string");
    const rels = (await zip.file(slide.replace(/slides\/(slide\d+\.xml)$/, "slides/_rels/$1.rels"))?.async("string")) ?? "";
    for (const frame of xml.matchAll(/<p:graphicFrame>[\s\S]*?<\/p:graphicFrame>/g)) {
      const ext = frame[0].match(/<a:ext cx="(\d+)" cy="(\d+)"\s*\/>/);
      const rid = frame[0].match(/<c:chart [^>]*r:id="([^"]+)"/)?.[1];
      if (!ext || !rid) continue;
      const target = rels.match(new RegExp(`<Relationship [^>]*Id="${rid}"[^>]*Target="([^"]+)"`))?.[1];
      const chart = target ? resolveTarget(slide, target) : undefined;
      const chartXml = chart ? await zip.file(chart)?.async("string") : undefined;
      if (!chart || !chartXml) continue;
      const gap = pieLegendGap(chartXml, Number(ext[1]) / EMU_PER_IN, Number(ext[2]) / EMU_PER_IN);
      if (gap !== null && gap > PIE_LEGEND_MAX_GAP_IN) out.push({ slide, chart, gapIn: Math.round(gap * 100) / 100 });
    }
  }
  return out;
}

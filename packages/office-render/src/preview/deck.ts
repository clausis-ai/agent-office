import JSZip from "jszip";
import { DECK_BODY_BAND_IN, OFF_CENTRE_MAX_IN, RULE_MIN_CLEARANCE_PT } from "../deck-layout";
import { BOLD_WIDTH, figureWidth, LINE_EM, textWidth, wrappedLines } from "../text-measure";
import { decodeXml, resolveTarget } from "../xml";
import { fontFindings, placeholderFindings, type PreviewDraft } from "./common";
import type { PreviewFinding } from "./types";
import { deckDesignFindings } from "./design";

// Level 1 for decks: the slides read back from the .pptx (positions, text,
// sizes, tables, charts) and measured with the engine's own text measurement,
// the numbers the deck compiler fits text with. Nothing is rendered.

const EMU_PER_PT = 12_700;
const pt = (emu: string | undefined, fallback = 0) => (emu === undefined ? fallback : Number(emu) / EMU_PER_PT);
const attr = (tag: string, name: string) => new RegExp(`\\b${name}="([^"]*)"`).exec(tag)?.[1];

export interface DeckRun {
  text: string;
  sizePt: number;
  bold: boolean;
  color?: string;
  highlight: boolean;
  font?: string;
}

export interface DeckPara {
  text: string;
  runs: DeckRun[];
  sizePt: number;
  bold: boolean;
  marLPt: number;
  /** First-line indent (negative: a hanging bullet). */
  indentPt: number;
  spcBefPt: number;
  spcAftPt: number;
  /** Line height factor (1 = single). */
  lnSpc: number;
  /** Fixed line height in points, when the paragraph sets one. */
  lnPt?: number;
  bullet?: string;
  level: number;
  align: "l" | "ctr" | "r" | "just";
}

export interface DeckTableCell {
  paras: DeckPara[];
  fill?: string;
  span: number;
  mar: { l: number; r: number; t: number; b: number };
}

export interface DeckChartSeries {
  name: string;
  values: (number | null)[];
  /** The series' own chart type in a combo chart (`line` in a column chart). */
  kind?: string;
  /** Plotted against the secondary (right) value axis. */
  secondary?: boolean;
  /** No fill and no line (the invisible base of a waterfall). */
  hidden?: boolean;
}

export interface DeckChart {
  type: string;
  title: string;
  categories: string[];
  series: DeckChartSeries[];
  colors: string[];
  /** Bar grouping: clustered, stacked or percentStacked. */
  grouping?: string;
}

export interface DeckShape {
  kind: "text" | "table" | "chart" | "picture" | "shape" | "line";
  x: number;
  y: number;
  w: number;
  h: number;
  /** Placeholder type (`title`, `sldNum`, `body`...), when it is one. */
  ph?: string;
  /** Drawn by the layout or master, not the slide. */
  inherited: boolean;
  geom: string;
  fill?: string;
  line?: string;
  lineW: number;
  paras: DeckPara[];
  insets: { l: number; t: number; r: number; b: number };
  anchor: "t" | "ctr" | "b";
  wrap: boolean;
  table?: { cols: number[]; rows: { h: number; cells: DeckTableCell[] }[] };
  chart?: DeckChart;
  /** Picture bytes and type, for drawing. */
  image?: { bytes: Uint8Array; mediaType: string };
}

export interface DeckSlide {
  /** 1-based. */
  n: number;
  hidden: boolean;
  background?: string;
  shapes: DeckShape[];
}

export interface DeckModel {
  widthPt: number;
  heightPt: number;
  slides: DeckSlide[];
  fonts: Set<string>;
  embeddedFonts: Set<string>;
}

async function relsOf(zip: JSZip, part: string): Promise<Map<string, string>> {
  const slash = part.lastIndexOf("/");
  const rels = await zip.file(`${part.slice(0, slash)}/_rels/${part.slice(slash + 1)}.rels`)?.async("string");
  const out = new Map<string, string>();
  for (const m of rels?.matchAll(/<Relationship\b[^>]*>/g) ?? []) {
    const id = attr(m[0], "Id");
    const target = attr(m[0], "Target");
    if (id && target && !/TargetMode="External"/.test(m[0])) out.set(id, resolveTarget(part, target));
  }
  return out;
}

const srgb = (xml: string | undefined) => (xml ? /<a:srgbClr val="([0-9A-Fa-f]{6})"/.exec(xml)?.[1]?.toUpperCase() : undefined);

/** The fill of an `spPr`/`tcPr`: its own solidFill, not one inside `a:ln`. */
function fillOf(props: string): string | undefined {
  const own = props.replace(/<a:ln\b[\s\S]*?<\/a:ln>/g, "");
  if (/<a:noFill\/>/.test(own) && !/<a:solidFill>/.test(own)) return undefined;
  return srgb(/<a:solidFill>([\s\S]*?)<\/a:solidFill>/.exec(own)?.[1]);
}

function parasOf(txBody: string, fonts: Set<string>, defaultPt = 18): DeckPara[] {
  const lst = /<a:lstStyle>([\s\S]*?)<\/a:lstStyle>/.exec(txBody)?.[1] ?? "";
  const lstPt = attr(/<a:defRPr\b[^>]*>/.exec(lst)?.[0] ?? "", "sz");
  const basePt = lstPt ? Number(lstPt) / 100 : defaultPt;
  const out: DeckPara[] = [];
  for (const p of txBody.matchAll(/<a:p>([\s\S]*?)<\/a:p>|<a:p\/>/g)) {
    const body = p[1] ?? "";
    const pPr = /<a:pPr\b[^>]*?(?:\/>|>[\s\S]*?<\/a:pPr>)/.exec(body)?.[0] ?? "";
    const pTag = /<a:pPr\b[^>]*>/.exec(pPr)?.[0] ?? "";
    const runs: DeckRun[] = [];
    for (const r of body.matchAll(/<a:(r|fld)\b[^>]*>([\s\S]*?)<\/a:\1>|<a:br\b[^>]*\/>/g)) {
      if (!r[1]) {
        runs.push({ text: "\n", sizePt: basePt, bold: false, highlight: false });
        continue;
      }
      const rPr = /<a:rPr\b[^>]*?(?:\/>|>[\s\S]*?<\/a:rPr>)/.exec(r[2]!)?.[0] ?? "";
      const tag = /<a:rPr\b[^>]*>/.exec(rPr)?.[0] ?? "";
      const text = [...r[2]!.matchAll(/<a:t>([^<]*)<\/a:t>/g)].map((m) => decodeXml(m[1]!)).join("");
      const sz = attr(tag, "sz");
      const font = attr(/<a:latin\b[^>]*>/.exec(rPr)?.[0] ?? "", "typeface");
      if (font) fonts.add(font);
      runs.push({
        text,
        sizePt: sz ? Number(sz) / 100 : basePt,
        bold: attr(tag, "b") === "1",
        color: srgb(/<a:solidFill>([\s\S]*?)<\/a:solidFill>/.exec(rPr)?.[1]),
        highlight: /<a:highlight>/.test(rPr),
        font,
      });
    }
    const end = attr(/<a:endParaRPr\b[^>]*>/.exec(body)?.[0] ?? "", "sz");
    const text = runs.map((r) => r.text).join("");
    const sizePt = runs.filter((r) => r.text.trim()).reduce((m, r) => Math.max(m, r.sizePt), 0) || (end ? Number(end) / 100 : basePt);
    const lnPct = /<a:lnSpc><a:spcPct val="(\d+)"/.exec(pPr)?.[1];
    const lnPts = /<a:lnSpc><a:spcPts val="(\d+)"/.exec(pPr)?.[1];
    const bu = /<a:buChar char="([^"]*)"/.exec(pPr)?.[1] ?? (/<a:buAutoNum\b/.test(pPr) ? "1." : undefined);
    out.push({
      text,
      runs,
      sizePt,
      bold: runs.some((r) => r.bold && r.text.trim()),
      marLPt: pt(attr(pTag, "marL")),
      indentPt: pt(attr(pTag, "indent")),
      spcBefPt: Number(/<a:spcBef><a:spcPts val="(\d+)"/.exec(pPr)?.[1] ?? 0) / 100,
      spcAftPt: Number(/<a:spcAft><a:spcPts val="(\d+)"/.exec(pPr)?.[1] ?? 0) / 100,
      lnSpc: lnPct ? Number(lnPct) / 100_000 : 1,
      ...(lnPts ? { lnPt: Number(lnPts) / 100 } : {}),
      ...(bu && !/<a:buNone\/>/.test(pPr) ? { bullet: decodeXml(bu) } : {}),
      level: Number(attr(pTag, "lvl") ?? 0),
      align: (attr(pTag, "algn") as DeckPara["align"]) ?? "l",
    });
  }
  return out;
}

const numbers = (xml: string) => {
  const count = Number(/<c:ptCount val="(\d+)"/.exec(xml)?.[1] ?? 0);
  const values: (number | null)[] = Array.from({ length: count }, () => null);
  for (const m of xml.matchAll(/<c:pt idx="(\d+)"[^>]*>\s*<c:v>([^<]*)<\/c:v>/g)) {
    const v = Number(m[2]);
    if (Number(m[1]) < count || count === 0) values[Number(m[1])] = Number.isFinite(v) ? v : null;
  }
  return values;
};

/** Chart type, title, categories and series values from a chart part's caches. */
export function parseChart(xml: string): DeckChart {
  const plot = /<c:plotArea>([\s\S]*?)<\/c:plotArea>/.exec(xml)?.[1] ?? xml;
  const typeTag = /<c:(bar|line|pie|doughnut|area|scatter|radar|bubble|bar3D|line3D|pie3D|area3D)Chart>/.exec(plot);
  let type = typeTag?.[1] ?? "unknown";
  if (type === "bar" && /<c:barDir val="col"\/>/.test(plot)) type = "column";
  // Value axes on the right carry the secondary series of a combo chart.
  const right = new Set([...plot.matchAll(/<c:valAx>([\s\S]*?)<\/c:valAx>/g)].filter((m) => /<c:axPos val="r"\/>/.test(m[1]!)).map((m) => /<c:axId val="(\d+)"\/>/.exec(m[1]!)?.[1]));
  const blocks = [...plot.matchAll(/<c:(bar|line|area|pie|doughnut|scatter)Chart>([\s\S]*?)<\/c:\1Chart>/g)];
  const sers: { xml: string; kind: string; secondary: boolean }[] = [];
  for (const b of blocks.length ? blocks : [["", type, plot] as unknown as RegExpMatchArray]) {
    const body = b[2]!;
    const kind = b[1] === "bar" ? (/<c:barDir val="col"\/>/.test(body) ? "column" : "bar") : b[1]!;
    const secondary = [...body.matchAll(/<c:axId val="(\d+)"\/>/g)].some((m) => right.has(m[1]));
    for (const m of body.matchAll(/<c:ser>([\s\S]*?)<\/c:ser>/g)) sers.push({ xml: m[1]!, kind, secondary });
  }
  const series = sers.map(({ xml: s, kind, secondary }, i) => ({
    name: decodeXml(/<c:tx>[\s\S]*?<c:v>([^<]*)<\/c:v>/.exec(s)?.[1] ?? `Series ${i + 1}`),
    values: numbers(/<c:(?:val|yVal)>([\s\S]*?)<\/c:(?:val|yVal)>/.exec(s)?.[1] ?? ""),
    ...(kind !== type ? { kind } : {}),
    ...(secondary ? { secondary } : {}),
    ...(/<c:spPr>\s*<a:noFill\/>/.test(s) ? { hidden: true } : {}),
  }));
  const cat = /<c:(?:cat|xVal)>([\s\S]*?)<\/c:(?:cat|xVal)>/.exec(sers[0]?.xml ?? "")?.[1] ?? "";
  const categories = [...cat.matchAll(/<c:pt idx="\d+"[^>]*>\s*<c:v>([^<]*)<\/c:v>/g)].map((m) => decodeXml(m[1]!));
  // The chart's own title sits before the plot area; axis titles are inside it.
  const title = [...(/<c:title>([\s\S]*?)<\/c:title>/.exec(xml.split("<c:plotArea>")[0] ?? "")?.[1] ?? "").matchAll(/<a:t>([^<]*)<\/a:t>/g)].map((m) => decodeXml(m[1]!)).join("");
  const colors = sers.map(({ xml: s }) => srgb(/<c:spPr>([\s\S]*?)<\/c:spPr>/.exec(s)?.[1]) ?? "");
  const dpt = [...(sers[0]?.xml ?? "").matchAll(/<c:dPt>([\s\S]*?)<\/c:dPt>/g)].map((m) => srgb(m[1]) ?? "");
  const grouping = /<c:grouping val="(\w+)"\/>/.exec(plot)?.[1];
  return { type, title, categories, series, colors: type === "pie" || type === "doughnut" ? dpt : colors, ...(grouping ? { grouping } : {}) };
}

const MEDIA: Record<string, string> = { png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", gif: "image/gif", svg: "image/svg+xml" };

async function shapesOf(zip: JSZip, part: string, fonts: Set<string>, inherited: boolean): Promise<DeckShape[]> {
  const xml = (await zip.file(part)?.async("string")) ?? "";
  const rels = await relsOf(zip, part);
  const tree = /<p:spTree>([\s\S]*)<\/p:spTree>/.exec(xml)?.[1] ?? "";
  const out: DeckShape[] = [];
  for (const m of tree.matchAll(/<p:(sp|graphicFrame|cxnSp|pic)\b[\s\S]*?<\/p:\1>/g)) {
    const s = m[0];
    const x = /<a:off x="(-?\d+)" y="(-?\d+)"\s*\/>\s*<a:ext cx="(\d+)" cy="(\d+)"\s*\/>/.exec(s);
    const phTag = /<p:ph\b[^>]*>/.exec(s)?.[0];
    const spPr = /<p:spPr\b[^>]*>([\s\S]*?)<\/p:spPr>/.exec(s)?.[1] ?? "";
    const ln = /<a:ln\b([^>]*)>([\s\S]*?)<\/a:ln>/.exec(spPr);
    const geom = attr(/<a:prstGeom\b[^>]*>/.exec(spPr)?.[0] ?? "", "prst") ?? (m[1] === "cxnSp" ? "line" : "rect");
    const txBody = /<p:txBody>([\s\S]*?)<\/p:txBody>/.exec(s)?.[1];
    const bodyPr = /<a:bodyPr\b[^>]*>/.exec(txBody ?? "")?.[0] ?? "";
    const base: DeckShape = {
      kind: "shape",
      x: pt(x?.[1]),
      y: pt(x?.[2]),
      w: pt(x?.[3]),
      h: pt(x?.[4]),
      ...(phTag ? { ph: attr(phTag, "type") ?? "body" } : {}),
      inherited,
      geom,
      fill: fillOf(spPr),
      line: ln && !/<a:noFill\/>/.test(ln[2]!) ? (srgb(ln[2]) ?? undefined) : undefined,
      lineW: ln ? pt(attr(`<x ${ln[1]}>`, "w"), 0.75) : 0,
      paras: txBody ? parasOf(txBody, fonts) : [],
      insets: {
        l: pt(attr(bodyPr, "lIns"), 7.2),
        t: pt(attr(bodyPr, "tIns"), 3.6),
        r: pt(attr(bodyPr, "rIns"), 7.2),
        b: pt(attr(bodyPr, "bIns"), 3.6),
      },
      anchor: (attr(bodyPr, "anchor") as DeckShape["anchor"]) ?? "t",
      wrap: attr(bodyPr, "wrap") !== "none",
    };
    if (!x) (base as DeckShape & { noPosition?: boolean }).w = -1;
    if (m[1] === "cxnSp" || geom === "line" || ((base.w === 0 || base.h === 0) && !txBody)) base.kind = "line";
    else if (m[1] === "pic") {
      base.kind = "picture";
      const target = rels.get(/r:embed="([^"]+)"/.exec(s)?.[1] ?? "");
      const bytes = target ? await zip.file(target)?.async("uint8array") : undefined;
      const ext = target?.split(".").pop()?.toLowerCase() ?? "";
      if (bytes && MEDIA[ext]) base.image = { bytes, mediaType: MEDIA[ext]! };
    } else if (m[1] === "graphicFrame") {
      const pf = /<p:xfrm>\s*<a:off x="(-?\d+)" y="(-?\d+)"\s*\/>\s*<a:ext cx="(\d+)" cy="(\d+)"/.exec(s);
      if (pf) Object.assign(base, { x: pt(pf[1]), y: pt(pf[2]), w: pt(pf[3]), h: pt(pf[4]) });
      if (/<a:tbl>/.test(s)) {
        base.kind = "table";
        const cols = [...s.matchAll(/<a:gridCol w="(\d+)"/g)].map((c) => pt(c[1]));
        const rows = [...s.matchAll(/<a:tr h="(\d+)"[^>]*>([\s\S]*?)<\/a:tr>/g)].map((r) => ({
          h: pt(r[1]),
          cells: [...r[2]!.matchAll(/<a:tc\b([^>]*)>([\s\S]*?)<\/a:tc>/g)]
            .filter((c) => !/\bhMerge="1"/.test(c[1]!))
            .map((c) => {
              const tcPr = /<a:tcPr\b[^>]*?(?:\/>|>[\s\S]*?<\/a:tcPr>)/.exec(c[2]!)?.[0] ?? "";
              const tcTag = /<a:tcPr\b[^>]*>/.exec(tcPr)?.[0] ?? "";
              return {
                paras: parasOf(/<a:txBody>([\s\S]*?)<\/a:txBody>/.exec(c[2]!)?.[1] ?? "", fonts),
                fill: fillOf(tcPr.replace(/<a:ln[LRTB]\b[\s\S]*?<\/a:ln[LRTB]>/g, "")),
                span: Number(attr(c[1]!, "gridSpan") ?? 1),
                mar: { l: pt(attr(tcTag, "marL"), 7.2), r: pt(attr(tcTag, "marR"), 7.2), t: pt(attr(tcTag, "marT"), 3.6), b: pt(attr(tcTag, "marB"), 3.6) },
              };
            }),
        }));
        base.table = { cols, rows };
      } else {
        const chartPart = rels.get(/<c:chart\b[^>]*r:id="([^"]+)"/.exec(s)?.[1] ?? "");
        if (chartPart) {
          base.kind = "chart";
          base.chart = parseChart((await zip.file(chartPart)?.async("string")) ?? "");
        }
      }
    } else if (base.paras.some((p) => p.text.trim())) base.kind = "text";
    out.push(base);
  }
  return out;
}

/** Reads the slides of a .pptx: shapes in points from the top-left corner, with their text, tables and charts. */
export async function parseDeck(bytes: Uint8Array): Promise<DeckModel> {
  const zip = await JSZip.loadAsync(bytes, { checkCRC32: true });
  const presRels = await relsOf(zip, "ppt/presentation.xml");
  const pres = (await zip.file("ppt/presentation.xml")?.async("string")) ?? "";
  const size = /<p:sldSz\b[^>]*>/.exec(pres)?.[0] ?? "";
  const fonts = new Set<string>();
  const embeddedFonts = new Set([...pres.matchAll(/<p:embeddedFont>[\s\S]*?typeface="([^"]+)"/g)].map((m) => decodeXml(m[1]!)));
  const slideParts = [...pres.matchAll(/<p:sldId\b[^>]*r:id="([^"]+)"/g)].map((m) => presRels.get(m[1]!)).filter((p): p is string => Boolean(p));
  const slides: DeckSlide[] = [];
  const cache = new Map<string, DeckShape[]>();
  const inheritedOf = async (part: string) => {
    if (!cache.has(part)) cache.set(part, await shapesOf(zip, part, new Set(), true));
    return cache.get(part)!;
  };
  for (const [i, part] of slideParts.entries()) {
    const xml = (await zip.file(part)?.async("string")) ?? "";
    const layoutPart = [...(await relsOf(zip, part)).values()].find((t) => t.includes("slideLayouts/"));
    const masterPart = layoutPart ? [...(await relsOf(zip, layoutPart)).values()].find((t) => t.includes("slideMasters/")) : undefined;
    const layout = layoutPart ? await inheritedOf(layoutPart) : [];
    const master = masterPart ? await inheritedOf(masterPart) : [];
    const own = await shapesOf(zip, part, fonts, false);
    for (const s of own) {
      if (s.w !== -1 || !s.ph) continue;
      const from = [...layout, ...master].find((l) => l.ph === s.ph && l.w > 0);
      if (from) Object.assign(s, { x: from.x, y: from.y, w: from.w, h: from.h });
      else s.w = 0;
    }
    const decor = [...master, ...layout].filter((s) => !s.ph);
    const bgOf = async (p?: string) => (p ? srgb(/<p:bg>([\s\S]*?)<\/p:bg>/.exec((await zip.file(p)?.async("string")) ?? "")?.[1]) : undefined);
    const background = srgb(/<p:bg>([\s\S]*?)<\/p:bg>/.exec(xml)?.[1]) ?? (await bgOf(layoutPart)) ?? (await bgOf(masterPart));
    slides.push({ n: i + 1, hidden: /<p:sld\b[^>]*\bshow="0"/.test(xml), ...(background ? { background } : {}), shapes: [...decor, ...own] });
  }
  return { widthPt: pt(attr(size, "cx"), 960), heightPt: pt(attr(size, "cy"), 540), slides, fonts, embeddedFonts };
}

// ---------------------------------------------------------------- measuring

/**
 * How much wider a paragraph sets than its regular widths: BOLD_WIDTH when all
 * of it is bold, in between when only some runs are (a bold "Impact:" label
 * before plain text). Counting a mixed line as all bold made one line two.
 */
export function boldScale(p: DeckPara): number {
  if (!p.bold) return 1;
  const runs = p.runs?.filter((r) => r.text.trim()) ?? [];
  const total = runs.reduce((a, r) => a + r.text.length, 0);
  if (!total) return BOLD_WIDTH;
  const bold = runs.filter((r) => r.bold).reduce((a, r) => a + r.text.length, 0);
  return 1 + (BOLD_WIDTH - 1) * (bold / total);
}

/** Lines a paragraph sets in `widthPt` (the engine's greedy wrap on Arial-class widths). */
export function paraLines(p: DeckPara, widthPt: number): number {
  if (!p.text.trim()) return 1;
  const scale = boldScale(p);
  // A short line (a stat figure) set by its exact widths, the way the compiler sized it.
  if (!p.text.includes("\n") && figureWidth(p.text, p.sizePt) * 72 * scale <= widthPt - p.marLPt) return 1;
  if (scale === BOLD_WIDTH) return wrappedLines(p.text, Math.max(0.1, (widthPt - p.marLPt) / 72), p.sizePt, true);
  return wrappedLines(p.text, Math.max(0.1, (widthPt - p.marLPt) / 72 / scale), p.sizePt, false);
}

const lineHeight = (p: DeckPara) => p.lnPt ?? p.sizePt * LINE_EM * p.lnSpc;

/** Estimated height in points of paragraphs set `widthPt` wide (no insets). */
export function parasHeight(paras: readonly DeckPara[], widthPt: number): number {
  return paras.reduce((h, p, i) => h + paraLines(p, widthPt) * lineHeight(p) + (i > 0 ? p.spcBefPt : 0) + (i < paras.length - 1 ? p.spcAftPt : 0), 0);
}

/** Where the text of a box sits vertically (points), from its anchor and estimated height. */
export function textExtent(s: DeckShape): { top: number; bottom: number; height: number } {
  const height = parasHeight(s.paras, s.w - s.insets.l - s.insets.r);
  const inner = s.h - s.insets.t - s.insets.b;
  const top = s.anchor === "b" ? s.y + s.insets.t + inner - height : s.anchor === "ctr" ? s.y + s.insets.t + (inner - height) / 2 : s.y + s.insets.t;
  return { top, bottom: top + height, height };
}

/** Estimated row heights of a slide table: each row at least its set height, taller when a cell wraps. */
export function tableRowHeights(s: DeckShape): number[] {
  const t = s.table!;
  return t.rows.map((r) => {
    let col = 0;
    let need = r.h;
    for (const c of r.cells) {
      const w = t.cols.slice(col, col + c.span).reduce((a, b) => a + b, 0);
      col += c.span;
      need = Math.max(need, parasHeight(c.paras, w - c.mar.l - c.mar.r) + c.mar.t + c.mar.b);
    }
    return need;
  });
}

const r1 = (n: number) => Math.round(n * 10) / 10;
const inches = (p: number) => `${r1(p / 72)} in`;

/** Content slides: the ones with a title placeholder (cover, section and closing slides have none). */
const isContentSlide = (slide: DeckSlide, heightPt: number) => slide.shapes.some((s) => s.ph === "title" && !s.inherited && s.y + s.h < heightPt * 0.3);
const isDecor = (s: DeckShape) => s.inherited || s.ph === "sldNum" || s.ph === "ftr" || s.ph === "dt" || s.kind === "line";

function bodyOf(slide: DeckSlide, heightPt: number) {
  const scale = heightPt / 540;
  const top = DECK_BODY_BAND_IN.top * 72 * scale;
  const bottom = DECK_BODY_BAND_IN.bottom * 72 * scale;
  const shapes = slide.shapes.filter((s) => !isDecor(s) && s.ph !== "title" && s.y + s.h / 2 >= top && s.y + s.h / 2 <= bottom);
  return { top, bottom, shapes };
}

/** The box a shape draws in: text by its estimate (height, widest line), everything else by its frame. */
function drawnExtent(s: DeckShape): { top: number; bottom: number; left: number; right: number } {
  if (s.kind === "text") {
    const e = textExtent(s);
    const widest = Math.max(...s.paras.map((p) => Math.min(s.w, textWidth(p.text, p.sizePt) * 72 * boldScale(p) + p.marLPt)));
    const align = s.paras[0]?.align ?? "l";
    const left = align === "ctr" ? s.x + (s.w - widest) / 2 : align === "r" ? s.x + s.w - widest : s.x + s.insets.l;
    return { top: e.top, bottom: e.bottom, left, right: left + widest };
  }
  const h = s.kind === "table" ? tableRowHeights(s).reduce((a, b) => a + b, 0) : s.h;
  return { top: s.y, bottom: s.y + h, left: s.x, right: s.x + s.w };
}

/** A chart, picture or large filled panel: its words do not show where the content sits. */
export const hasFrame = (slide: DeckSlide, deck: DeckModel) =>
  slide.shapes.some((s) => !s.inherited && (s.kind === "chart" || s.kind === "picture" || (s.kind === "shape" && s.fill && s.w * s.h > 0.1 * deck.widthPt * deck.heightPt)));

const where = (n: number) => `slide ${n}`;
const spec = (n: number) => `slides[${n - 1}]`;

/** The level 1 findings of a deck. */
export function checkDeck(deck: DeckModel): PreviewFinding[] {
  const out: PreviewFinding[] = [];
  const add = (id: string, severity: PreviewFinding["severity"], n: number, message: string, fix: string) =>
    out.push({ id, severity, location: where(n), message, fix, level: 1 });
  for (const slide of deck.slides) {
    const n = slide.n;
    for (const s of slide.shapes) {
      if (s.inherited) continue;
      if (s.w > 0 && (s.x < -2 || s.y < -2 || s.x + s.w > deck.widthPt + 2 || s.y + s.h > deck.heightPt + 2)) {
        add("off-slide", "error", n, `A ${s.kind} reaches past the slide edge.`, `Shorten the content of ${spec(n)} so the compiler can place it inside the slide.`);
      }
      if (s.kind === "text") {
        const inner = s.w - s.insets.l - s.insets.r;
        const room = s.h - s.insets.t - s.insets.b;
        const { height } = textExtent(s);
        const label = JSON.stringify(s.paras.find((p) => p.text.trim())?.text.slice(0, 40) ?? "");
        // Slide number, date and footer boxes are template furniture sized to one short line.
        const furniture = s.ph === "sldNum" || s.ph === "dt" || s.ph === "ftr";
        if (s.wrap && !furniture && height > room + 2) {
          const over = height - room;
          add(
            "text-overflow",
            over > Math.max(12, room * 0.1) ? "error" : "warning",
            n,
            `Text ${label}${s.ph === "title" ? " (title)" : ""} needs ${inches(height)} but its box holds ${inches(room)}: it runs ${inches(over)} past the box.`,
            s.ph === "title" ? `Shorten the title of ${spec(n)}.` : `Cut words in ${spec(n)} or split it into two slides.`,
          );
        }
        if (!s.wrap) {
          const widest = Math.max(...s.paras.map((p) => textWidth(p.text, p.sizePt) * 72 * boldScale(p)));
          if (widest > inner + 2) add("text-overflow", "error", n, `Text ${label} is ${inches(widest)} wide on one line; its box is ${inches(inner)}.`, `Shorten the text in ${spec(n)}.`);
        }
        for (const p of s.paras) {
          const word = p.text.split(/\s+/).find((w) => w.length >= 5 && textWidth(w, p.sizePt) * 72 * (p.bold ? BOLD_WIDTH : 1) > inner - p.marLPt + 1);
          if (word && s.wrap) add("word-break", "warning", n, `The word "${word}" is wider than its box and breaks across lines.`, `Use a shorter word or fewer words in ${spec(n)}.`);
        }
      }
      if (s.kind === "table") {
        const heights = tableRowHeights(s);
        const bottom = s.y + heights.reduce((a, b) => a + b, 0);
        const limit = bodyOf(slide, deck.heightPt).bottom;
        if (bottom > limit + 6) {
          add("table-overflow", bottom > deck.heightPt ? "error" : "warning", n, `The table runs ${inches(bottom - limit)} below the slide body${bottom > deck.heightPt ? ", past the slide edge" : ", into the footer"}.`, `Keep about six rows in ${spec(n)}, shorten cell text, or move the full table into a workbook.`);
        }
        s.table!.rows.forEach((r, ri) => {
          let col = 0;
          r.cells.forEach((c, ci) => {
            const w = s.table!.cols.slice(col, col + c.span).reduce((a, b) => a + b, 0) - c.mar.l - c.mar.r;
            col += c.span;
            const word = c.paras.flatMap((p) => p.text.split(/\s+/).map((t) => ({ t, p }))).find(({ t, p }) => t.length >= 4 && textWidth(t, p.sizePt) * 72 * (p.bold ? BOLD_WIDTH : 1) > w + 1);
            if (word) add("cell-clipped", "warning", n, `Table row ${ri + 1}, column ${ci + 1}: "${word.t}" is wider than the column and breaks.`, `Shorten the cell or use fewer columns in ${spec(n)}.`);
          });
        });
      }
      if (s.kind === "chart") {
        const values = s.chart!.series.flatMap((x) => x.values);
        const known = values.filter((v): v is number => v !== null);
        if (!s.chart!.series.length || !known.length) add("chart-empty", "error", n, `The ${s.chart!.type} chart has no data.`, `Give the chart values from the request in ${spec(n)}, or use a table with placeholder cells instead.`);
        else if (known.every((v) => v === 0)) add("chart-empty", "warning", n, `The ${s.chart!.type} chart shows only zeros.`, `Check the values of ${spec(n)}.chart.`);
      }
      if (s.ph && !["sldNum", "ftr", "dt"].includes(s.ph) && s.kind !== "table" && s.kind !== "chart" && s.kind !== "picture" && !s.paras.some((p) => p.text.trim())) {
        add("empty-placeholder", "warning", n, `An empty ${s.ph} placeholder shows "Click to add text" in PowerPoint.`, `Give ${spec(n)} the text this slide kind needs, or choose another kind.`);
      }
    }
    if (!isContentSlide(slide, deck.heightPt) || slide.hidden) continue;
    const body = bodyOf(slide, deck.heightPt);
    const band = body.bottom - body.top;
    const extents = body.shapes.map(drawnExtent);
    // The box around everything the body draws, against the body band.
    const fill = extents.length ? ((Math.max(...extents.map((e) => e.right)) - Math.min(...extents.map((e) => e.left))) * (Math.max(...extents.map((e) => e.bottom)) - Math.min(...extents.map((e) => e.top)))) / (band * deck.widthPt) : 0;
    if (fill < 0.04) {
      add("near-empty", "warning", n, `The slide body is almost empty (its content covers ${Math.round(fill * 100)}% of the space under the title).`, `Merge ${spec(n)} with another slide, or show the figure as a stat or a chart.`);
    } else if (extents.length) {
      const top = Math.min(...extents.map((e) => e.top));
      const bottom = Math.max(...extents.map((e) => e.bottom));
      const gapTop = top - body.top;
      const gapBottom = body.bottom - bottom;
      if (bottom - top < band * 0.65 && Math.abs(gapBottom - gapTop) > OFF_CENTRE_MAX_IN * 72 && !hasFrame(slide, deck)) {
        add("off-centre", "warning", n, `The content sits ${gapTop < gapBottom ? "high" : "low"} on the slide: ${inches(gapTop)} above it, ${inches(gapBottom)} below.`, `Add content to ${spec(n)} or choose a slide kind that fills the space (stat, chart); the compiler centres short groups.`);
      }
    }
    const title = slide.shapes.find((s) => s.ph === "title" && !s.inherited);
    const rule = title && slide.shapes.find((s) => s.kind === "shape" && s.h <= 6 && s.w <= 200 && s.fill && s.y >= title.y + title.h - 4 && s.y <= title.y + title.h + 30 && s.x < title.x + title.w && s.x + s.w > title.x);
    if (title && rule) {
      const textBottom = title.anchor === "b" ? title.y + title.h - title.insets.b : textExtent(title).bottom;
      const clearance = rule.y - textBottom;
      if (clearance < RULE_MIN_CLEARANCE_PT) add("rule-clearance", "warning", n, `The accent rule sits ${r1(clearance)} pt under the title; it touches the letters.`, `Shorten the title of ${spec(n)} so it sets on fewer lines.`);
    }
    const columns = body.shapes.filter((s) => s.kind === "text" && s.paras.length > 1);
    for (const a of columns) {
      for (const b of columns) {
        if (b.x <= a.x + a.w - 2 || Math.abs(a.y - b.y) > 12 || Math.abs(a.w - b.w) > Math.max(a.w, b.w) * 0.25) continue;
        const ha = textExtent(a).height;
        const hb = textExtent(b).height;
        if (Math.max(ha, hb) > 2 * Math.min(ha, hb) && Math.abs(ha - hb) > 108) {
          add("unbalanced-columns", "warning", n, `The two columns are unbalanced: ${inches(ha)} of text on the left, ${inches(hb)} on the right.`, `Move points between the columns of ${spec(n)}, or use a bullets slide.`);
        }
      }
    }
  }
  return out;
}

/** One line per slide: titles, bullet counts, table sizes, chart types. */
export function outlineDeck(deck: DeckModel): string[] {
  return deck.slides.map((slide) => {
    const parts: string[] = [];
    const own = slide.shapes.filter((s) => !isDecor(s));
    const title = own.find((s) => s.ph === "title") ?? own.filter((s) => s.kind === "text").sort((a, b) => b.paras[0]!.sizePt - a.paras[0]!.sizePt)[0];
    if (title) parts.push(`title "${title.paras.map((p) => p.text).join(" ").trim()}"`);
    for (const s of own) {
      if (s === title) continue;
      if (s.kind === "text") {
        const bullets = s.paras.filter((p) => p.bullet && p.text.trim());
        if (bullets.length) {
          const sub = bullets.filter((p) => p.level > 0).length;
          parts.push(`${bullets.length} bullet${bullets.length === 1 ? "" : "s"}${sub ? ` (${sub} sub)` : ""}`);
        } else {
          const text = s.paras.map((p) => p.text).join(" ").trim();
          if (text) parts.push(`text "${text.length > 60 ? `${text.slice(0, 57)}...` : text}"`);
        }
      } else if (s.kind === "table") parts.push(`table ${s.table!.rows.length}x${s.table!.cols.length}`);
      else if (s.kind === "chart") {
        const c = s.chart!;
        parts.push(`${c.type} chart${c.title ? ` "${c.title}"` : ""}, ${c.series.length} series x ${Math.max(0, ...c.series.map((x) => x.values.length))} points`);
      } else if (s.kind === "picture") parts.push("picture");
    }
    return `Slide ${slide.n}${slide.hidden ? " (hidden)" : ""}: ${parts.join("; ") || "empty"}`;
  });
}

/** Level 1 for a deck: the model, its findings and outline. */
export async function previewDeck(bytes: Uint8Array): Promise<PreviewDraft & { deck: DeckModel }> {
  const deck = await parseDeck(bytes);
  const texts = deck.slides.flatMap((s) => s.shapes.filter((x) => !x.inherited).flatMap((x) => [...x.paras, ...(x.table?.rows.flatMap((r) => r.cells.flatMap((c) => c.paras)) ?? [])].map((p) => ({ text: p.text, location: where(s.n) }))));
  const findings = [...checkDeck(deck), ...deckDesignFindings(deck), ...placeholderFindings(texts), ...fontFindings(deck.fonts, deck.embeddedFonts)];
  return { deck, count: deck.slides.length, outline: outlineDeck(deck), findings };
}

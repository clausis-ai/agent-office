import { execFile } from "node:child_process";
import { mkdtemp, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import JSZip from "jszip";
import type { OfficeTools } from "./tools";
import { decodeXml, resolveTarget } from "./xml";

// Deck layout scan: measures, on LibreOffice's PDF of a deck,
// the two defects a slide can show that no compiler estimate reports by
// itself: a word set across two lines (the box is too narrow for it) and text
// drawn outside the shape that holds it (the box is too small for its lines).
// LibreOffice ignores normAutofit, so it draws overflowing text past the box
// instead of shrinking it, which is what makes the second check possible.

const EMU_PER_PT = 12_700;
/** Glyph boxes in pdftotext reach a little past the line (descenders, bottom-anchored titles). */
const OFF_BOX_TOLERANCE_PT = 3;
/** Words shorter than this are not checked for breaks (articles, figures, slide numbers). */
const MIN_WORD = 5;

export interface PdfWord {
  text: string;
  x0: number;
  y0: number;
  x1: number;
  y1: number;
}

export interface PdfPage {
  width: number;
  height: number;
  words: PdfWord[];
}

/** One text-bearing shape, in points from the slide's top-left corner. */
export interface TextBox {
  x0: number;
  y0: number;
  x1: number;
  y1: number;
  /** Letter/digit tokens of the text the shape holds (charts: their labels and cached values). */
  tokens: Set<string>;
  /** A chart frame: its tokens only place words, they are not all drawn. */
  chart: boolean;
}

export interface DeckLayoutScan {
  /** Words (5+ letters) of a slide that never appear whole on its rendered page: broken across lines or cut off. */
  brokenWords: { slide: number; word: string }[];
  /** Rendered words lying outside every shape that holds that word, by how far (pt). */
  offBox: { slide: number; word: string; byPt: number }[];
}

const tokensOf = (text: string) => text.split(/[^\p{L}\p{N}]+/u).filter(Boolean);

/** Parses `pdftotext -bbox` output into pages of positioned words. */
export function parseBboxHtml(html: string): PdfPage[] {
  const pages: PdfPage[] = [];
  const pageRe = /<page width="([\d.]+)" height="([\d.]+)">([\s\S]*?)<\/page>/g;
  const wordRe = /<word xMin="([\d.-]+)" yMin="([\d.-]+)" xMax="([\d.-]+)" yMax="([\d.-]+)">([^<]*)<\/word>/g;
  for (const p of html.matchAll(pageRe)) {
    const words: PdfWord[] = [];
    for (const w of p[3]!.matchAll(wordRe)) {
      words.push({ x0: Number(w[1]), y0: Number(w[2]), x1: Number(w[3]), y1: Number(w[4]), text: decodeXml(w[5]!) });
    }
    pages.push({ width: Number(p[1]), height: Number(p[2]), words });
  }
  return pages;
}

/** Runs Poppler's `pdftotext -bbox` (next to pdftoppm) on a PDF. */
export async function pdfWords(pdf: Uint8Array, tools: OfficeTools, timeoutMs = 60_000): Promise<PdfPage[]> {
  const pdftotext = tools.pdftoppm.replace(/pdftoppm$/, "pdftotext");
  const dir = await mkdtemp(join(tmpdir(), "office-render-bbox-"));
  try {
    const path = join(dir, "file.pdf");
    await writeFile(path, pdf);
    const html = await new Promise<string>((resolve, reject) => {
      execFile(pdftotext, ["-bbox", "-enc", "UTF-8", path, "-"], { timeout: timeoutMs, maxBuffer: 32 << 20 }, (err, out) =>
        err ? reject(new Error(`pdftotext failed: ${err.message}`)) : resolve(out),
      );
    });
    return parseBboxHtml(html);
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
}

const SHAPE_RE = /<p:(sp|graphicFrame|cxnSp)\b[\s\S]*?<\/p:\1>/g;
const XFRM_RE = /<a:off x="(-?\d+)" y="(-?\d+)"\s*\/>\s*<a:ext cx="(\d+)" cy="(\d+)"\s*\/>/;
const textOf = (xml: string) => [...xml.matchAll(/<(?:a:t|c:v)>([^<]*)<\/(?:a:t|c:v)>/g)].map((m) => decodeXml(m[1]!)).join(" ");

async function relsOf(zip: JSZip, part: string): Promise<Map<string, string>> {
  const slash = part.lastIndexOf("/");
  const rels = await zip.file(`${part.slice(0, slash)}/_rels/${part.slice(slash + 1)}.rels`)?.async("string");
  const out = new Map<string, string>();
  for (const m of rels?.matchAll(/<Relationship\b[^>]*>/g) ?? []) {
    const id = /\bId="([^"]+)"/.exec(m[0])?.[1];
    const target = /\bTarget="([^"]+)"/.exec(m[0])?.[1];
    if (id && target && !/TargetMode="External"/.test(m[0])) out.set(id, resolveTarget(part, target));
  }
  return out;
}

interface RawShape {
  rect: [number, number, number, number] | null;
  ph: string | null;
  text: string;
  /** Text drawn from a chart part: hidden legends and series names are never on the page, so no break check. */
  chart: boolean;
}

const sumOf = (xml: string, re: RegExp) => [...xml.matchAll(re)].reduce((n, m) => n + Number(m[1]), 0);

async function shapesOf(zip: JSZip, part: string): Promise<RawShape[]> {
  const xml = (await zip.file(part)?.async("string")) ?? "";
  const rels = await relsOf(zip, part);
  const shapes: RawShape[] = [];
  for (const m of xml.matchAll(SHAPE_RE)) {
    const s = m[0];
    const x = XFRM_RE.exec(s);
    const ph = /<p:ph\b([^>]*)>/.exec(s);
    let text = textOf(s);
    const chartId = /<c:chart\b[^>]*r:id="([^"]+)"/.exec(s)?.[1];
    const chartPart = chartId ? rels.get(chartId) : undefined;
    if (chartPart) text += ` ${textOf((await zip.file(chartPart)?.async("string")) ?? "")}`;
    // A table's frame keeps the height it was created with; its rows decide what is drawn.
    const tbl = /<a:tbl>/.test(s) && x ? { w: sumOf(s, /<a:gridCol w="(\d+)"/g), h: sumOf(s, /<a:tr h="(\d+)"/g) } : null;
    const phKey = ph ? `${/\btype="([^"]+)"/.exec(ph[1]!)?.[1] ?? "body"}#${/\bidx="([^"]+)"/.exec(ph[1]!)?.[1] ?? ""}` : null;
    const rect: RawShape["rect"] = x ? [Number(x[1]), Number(x[2]), tbl?.w || Number(x[3]), tbl?.h || Number(x[4])] : null;
    shapes.push({ rect, ph: phKey, text, chart: Boolean(chartPart) });
  }
  return shapes;
}

const box = (rect: [number, number, number, number], text: string, chart = false): TextBox => ({
  x0: rect[0] / EMU_PER_PT,
  y0: rect[1] / EMU_PER_PT,
  x1: (rect[0] + rect[2]) / EMU_PER_PT,
  y1: (rect[1] + rect[3]) / EMU_PER_PT,
  tokens: new Set(tokensOf(text)),
  chart,
});

/**
 * Text-bearing shapes per slide, in presentation order: the slide's own shapes
 * (a placeholder without its own position takes its layout's, then master's),
 * plus the text its layout and master draw outside placeholders (footers).
 * Group transforms are not applied (our compiler writes no groups).
 */
export async function deckTextBoxes(pptx: Uint8Array): Promise<TextBox[][]> {
  const zip = await JSZip.loadAsync(pptx);
  const presRels = await relsOf(zip, "ppt/presentation.xml");
  const pres = (await zip.file("ppt/presentation.xml")?.async("string")) ?? "";
  const slideParts = [...pres.matchAll(/<p:sldId\b[^>]*r:id="([^"]+)"/g)].map((m) => presRels.get(m[1]!)).filter((p): p is string => Boolean(p));
  const out: TextBox[][] = [];
  for (const slidePart of slideParts) {
    const layoutPart = [...(await relsOf(zip, slidePart)).values()].find((t) => t.includes("slideLayouts/"));
    const masterPart = layoutPart ? [...(await relsOf(zip, layoutPart)).values()].find((t) => t.includes("slideMasters/")) : undefined;
    const layout = layoutPart ? await shapesOf(zip, layoutPart) : [];
    const master = masterPart ? await shapesOf(zip, masterPart) : [];
    const inherited = (ph: string) => {
      const [type, idx] = ph.split("#");
      for (const level of [layout, master]) {
        const hit = level.find((s) => s.ph === ph && s.rect) ?? level.find((s) => s.ph?.split("#")[0] === type && s.rect) ?? (idx ? level.find((s) => s.ph?.endsWith(`#${idx}`) && s.rect) : undefined);
        if (hit) return hit.rect;
      }
      return null;
    };
    const boxes: TextBox[] = [];
    for (const s of await shapesOf(zip, slidePart)) {
      const rect = s.rect ?? (s.ph ? inherited(s.ph) : null);
      if (rect && s.text.trim()) boxes.push(box(rect, s.text, s.chart));
    }
    for (const s of [...layout, ...master]) if (!s.ph && s.rect && s.text.trim()) boxes.push(box(s.rect, s.text));
    out.push(boxes);
  }
  return out;
}

/** Compares a deck's shapes with its rendered pages (same order, one page per slide). */
export function scanDeckLayout(slides: readonly TextBox[][], pages: readonly PdfPage[]): DeckLayoutScan {
  const scan: DeckLayoutScan = { brokenWords: [], offBox: [] };
  slides.forEach((boxes, i) => {
    const page = pages[i];
    if (!page) return;
    const slide = i + 1;
    const rendered = new Set(page.words.flatMap((w) => tokensOf(w.text)));
    const expected = new Set(boxes.flatMap((b) => (b.chart ? [] : [...b.tokens])).filter((t) => t.length >= MIN_WORD && /\p{L}/u.test(t)));
    for (const word of expected) if (!rendered.has(word)) scan.brokenWords.push({ slide, word });
    for (const w of page.words) {
      const tokens = tokensOf(w.text);
      const holders = boxes.filter((b) => tokens.some((t) => b.tokens.has(t)));
      if (!holders.length) continue;
      const overshoot = (b: TextBox) => Math.max(b.x0 - w.x0, b.y0 - w.y0, w.x1 - b.x1, w.y1 - b.y1, 0);
      const byPt = Math.min(...holders.map(overshoot));
      if (byPt > OFF_BOX_TOLERANCE_PT) scan.offBox.push({ slide, word: w.text, byPt: Math.round(byPt * 10) / 10 });
    }
  });
  return scan;
}

/** The deck's layout defects as LibreOffice drew them (`pdf` = `renderToPngs(pptx, "pptx").pdf`). */
export async function deckLayoutScan(pptx: Uint8Array, pdf: Uint8Array, tools: OfficeTools): Promise<DeckLayoutScan> {
  return scanDeckLayout(await deckTextBoxes(pptx), await pdfWords(pdf, tools));
}

/** Empty space (inches) between a band's edges and the rendered words inside it. */
export interface BodyGaps {
  topIn: number;
  bottomIn: number;
}

/** How far apart a group's top and bottom gaps may be before it reads as pushed to one edge. */
export const OFF_CENTRE_MAX_IN = 1;

/** The slide body band (inches) the deck compiler centres groups in, between the title rule and the footer; the same for 16:9 and 4:3. */
export const DECK_BODY_BAND_IN = { top: 1.55, bottom: 6.75 } as const;

/**
 * Slide kinds whose body the deck compiler centres by its measured height:
 * stat and timeline groups, and short bullet and two-column lists (a long list
 * fills the band from the top, so its gaps are small on both sides).
 */
export const CENTRED_SLIDE_KINDS: readonly string[] = ["stat", "timeline", "bullets", "twoColumn"];

export interface OffCentreSlide extends BodyGaps {
  /** 1-based slide number. */
  slide: number;
  kind: string;
}

/**
 * Slides of a centred kind whose body group sits off the band's centre by more
 * than `OFF_CENTRE_MAX_IN` (top and bottom gaps compared). `kinds[i]` is the
 * kind of slide i + 1, `pages[i]` its rendered page.
 */
export function offCentreSlides(kinds: readonly string[], pages: readonly PdfPage[], band: { top: number; bottom: number } = DECK_BODY_BAND_IN): OffCentreSlide[] {
  const out: OffCentreSlide[] = [];
  kinds.forEach((kind, i) => {
    const gaps = CENTRED_SLIDE_KINDS.includes(kind) && pages[i] ? bodyGaps(pages[i]!, band.top, band.bottom) : null;
    if (gaps && Math.abs(gaps.bottomIn - gaps.topIn) > OFF_CENTRE_MAX_IN) out.push({ slide: i + 1, kind, ...gaps });
  });
  return out;
}

/**
 * The gaps above and below the words a page draws inside a horizontal band
 * (the slide body between the title and the footer), from a word's vertical
 * centre; null when the band holds no words. A slide that centres a group
 * (stats, timeline) should show about equal gaps; one with a short group
 * pinned near the top shows a large bottom gap.
 */
export function bodyGaps(page: PdfPage, bandTopIn: number, bandBottomIn: number): BodyGaps | null {
  const top = bandTopIn * 72;
  const bottom = bandBottomIn * 72;
  const inBand = page.words.filter((w) => {
    const mid = (w.y0 + w.y1) / 2;
    return mid >= top && mid <= bottom;
  });
  if (!inBand.length) return null;
  const round = (pt: number) => Math.round((pt / 72) * 100) / 100;
  return {
    topIn: round(Math.min(...inBand.map((w) => w.y0)) - top),
    bottomIn: round(bottom - Math.max(...inBand.map((w) => w.y1))),
  };
}

/** Least clear space (points) wanted between a title's lowest glyph and the accent rule under it. */
export const RULE_MIN_CLEARANCE_PT = 6;

/**
 * Clear space in points between a horizontal rule (`rule`, in points from the
 * slide's top-left corner) and the lowest rendered word above it that overlaps
 * it horizontally; null when no word sits above the rule. pdftotext word boxes
 * reach down to the font's descent, so a "q" or "y" on the title's last line
 * counts at its full depth. Below `RULE_MIN_CLEARANCE_PT` the rule reads as
 * touching the letters.
 */
export function ruleClearance(page: PdfPage, rule: { x0: number; x1: number; y0: number }): number | null {
  const above = page.words.filter((w) => w.x1 > rule.x0 && w.x0 < rule.x1 && (w.y0 + w.y1) / 2 < rule.y0);
  if (!above.length) return null;
  return Math.round((rule.y0 - Math.max(...above.map((w) => w.y1))) * 10) / 10;
}

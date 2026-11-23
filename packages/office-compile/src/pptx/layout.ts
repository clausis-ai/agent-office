// Geometry, colour and text-fit helpers for the deck compiler. Every number a
// slide uses comes from here, so all slide kinds sit on one grid and one size
// ladder instead of per-slide guesses.

import { BOLD_WIDTH, figureWidth, LINE_EM, textWidth, wrappedLines } from "@vatsonai/office-render";

export { BOLD_WIDTH, figureWidth, textWidth, wrappedLines };

export interface SlideGeometry {
  /** Slide width in inches (16:9 = 13.333, 4:3 = 10). */
  w: number;
  h: number;
  /** Left/right margin. */
  mx: number;
  /** Content width between the margins. */
  cw: number;
  titleY: number;
  titleH: number;
  /** The short accent rule under the content-slide title. */
  rule: { x: number; y: number; w: number; h: number };
  /** Top of the content area under the title. */
  bodyY: number;
  /** Bottom of the content area (footer band starts below it). */
  bodyBottom: number;
  footerY: number;
}

/**
 * Clear space between the title box and its accent rule. The title is
 * bottom-anchored, so the last line's descenders ("q", "y", "g") end at the
 * box's bottom edge whatever the line count; at 0.05 in the rule touched them
 * in LibreOffice renders. 0.12 in is about 0.3 em of the 28 pt title.
 */
export const TITLE_RULE_GAP_IN = 0.12;

export function geometry(aspect: "16:9" | "4:3"): SlideGeometry {
  const w = aspect === "4:3" ? 10 : 13.333;
  const h = 7.5;
  const mx = aspect === "4:3" ? 0.5 : 0.6;
  const titleY = 0.38;
  const titleH = 0.9;
  return {
    w,
    h,
    mx,
    cw: w - 2 * mx,
    titleY,
    titleH,
    rule: { x: mx, y: titleY + titleH + TITLE_RULE_GAP_IN, w: 0.9, h: 0.06 },
    bodyY: 1.55,
    bodyBottom: 6.75,
    footerY: 6.95,
  };
}

/** Type sizes in points. Body text steps down the ladder until it fits, never below `min`. */
export const TYPE = {
  coverTitle: 40,
  sectionTitle: 36,
  // From the design system's deck scale: a 32 pt title reads as a headline on a 13.3 in wide slide.
  slideTitle: 32,
  body: [22, 20, 18, 16] as const,
  column: [20, 18, 16, 14] as const,
  table: [18, 16, 14, 12, 11] as const,
  takeaway: 18,
  caption: 14,
  footer: 10,
} as const;

/** Inner text inset pptxgenjs uses on each side of a text box (0.1 in). */
const INSET = 0.1;

export interface FitParagraph {
  text: string;
  /** Indent in inches (bullet hang plus level). */
  indent?: number;
  /** Space after the paragraph in points. */
  spaceAfterPt?: number;
  /** Set in bold (titles): glyphs ~8% wider. */
  bold?: boolean;
}

/** Estimated height in inches of paragraphs set in a box of `widthIn`. */
export function textHeight(paras: readonly FitParagraph[], widthIn: number, fontPt: number, inset = INSET): number {
  const inner = widthIn - 2 * inset;
  let pt = 0;
  paras.forEach((p, i) => {
    pt += wrappedLines(p.text, inner - (p.indent ?? 0), fontPt, p.bold) * fontPt * LINE_EM;
    if (i < paras.length - 1) pt += p.spaceAfterPt ?? 0;
  });
  return pt / 72 + 2 * inset;
}

export interface FitResult {
  fontPt: number;
  /** False when even the smallest size overflows the box. */
  fits: boolean;
  heightIn: number;
}

/** Largest size on the ladder whose estimated height fits the box. */
export function fitText(
  paras: readonly FitParagraph[] | ((fontPt: number) => FitParagraph[]),
  box: { w: number; h: number },
  ladder: readonly number[],
  /** Inner margin of the box in inches; 0 for boxes drawn with `margin: 0`. */
  inset = INSET,
): FitResult {
  let last: FitResult = { fontPt: ladder[ladder.length - 1], fits: false, heightIn: Number.POSITIVE_INFINITY };
  for (const pt of ladder) {
    const list = typeof paras === "function" ? paras(pt) : paras;
    const heightIn = textHeight(list, box.w, pt, inset);
    last = { fontPt: pt, fits: heightIn <= box.h, heightIn };
    if (last.fits) return last;
  }
  return last;
}

// ---------------------------------------------------------------- colour

const toRgb = (hex: string) => [0, 2, 4].map((i) => Number.parseInt(hex.slice(i, i + 2), 16));
const toHex = (rgb: number[]) =>
  rgb.map((v) => Math.round(Math.min(255, Math.max(0, v))).toString(16).padStart(2, "0")).join("").toUpperCase();

/** Linear blend: t=0 gives `a`, t=1 gives `b`. */
export function mix(a: string, b: string, t: number): string {
  const x = toRgb(a);
  const y = toRgb(b);
  return toHex(x.map((v, i) => v + (y[i] - v) * t));
}

/** WCAG relative luminance. */
export function luminance(hex: string): number {
  const [r, g, b] = toRgb(hex).map((v) => {
    const c = v / 255;
    return c <= 0.03928 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4;
  });
  return 0.2126 * r + 0.7152 * g + 0.0722 * b;
}

export function contrastRatio(a: string, b: string): number {
  const [hi, lo] = [luminance(a), luminance(b)].sort((x, y) => y - x);
  return (hi + 0.05) / (lo + 0.05);
}

/** White or near-black, whichever reads better on `bg`. */
export function textOn(bg: string, light = "FFFFFF", dark = "111827"): string {
  return contrastRatio(light, bg) >= contrastRatio(dark, bg) ? light : dark;
}

/** Series colours: the two accents first, then blends that stay distinct from them. */
export function chartPalette(colors: { ink: string; paper: string; accent: string; accent2: string; muted: string }, n: number): string[] {
  const base = [
    colors.accent,
    colors.accent2,
    mix(colors.accent, colors.ink, 0.45),
    mix(colors.accent2, colors.paper, 0.45),
    colors.muted,
    mix(colors.accent, colors.paper, 0.55),
  ];
  return Array.from({ length: n }, (_, i) => base[i % base.length]);
}

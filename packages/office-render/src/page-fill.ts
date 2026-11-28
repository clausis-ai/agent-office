import type { PdfPage } from "./deck-layout";

// Page fill measures for a rendered file (docx/xlsx pages, pptx slides), on
// the words pdftotext places: how much of a page is empty. The benchmark
// scorecard counted a page "near empty" at an empty-area ratio of 0.95 (one
// bullet on page 3, an assumptions sheet alone on page 2).

/** Height of one band in points. */
export const EMPTY_BAND_PT = 20;
/** A page this empty or more is near-empty. */
export const NEAR_EMPTY_RATIO = 0.9;

/**
 * Share of the page's 20 pt horizontal bands that hold no word, from 0 (text
 * on every band) to 1 (a blank page). Charts and pictures count only by the
 * words in them.
 */
export function emptyAreaRatio(page: PdfPage, bandPt: number = EMPTY_BAND_PT): number {
  const bands = Math.max(1, Math.ceil(page.height / bandPt));
  const used = new Set<number>();
  for (const w of page.words) {
    for (let b = Math.floor(w.y0 / bandPt); b <= Math.floor((w.y1 - 0.01) / bandPt); b++) if (b >= 0 && b < bands) used.add(b);
  }
  return 1 - used.size / bands;
}

/** Indexes (0-based) of near-empty pages: the empty-area ratio at or above `NEAR_EMPTY_RATIO`. */
export function nearEmptyPages(pages: readonly PdfPage[], threshold: number = NEAR_EMPTY_RATIO): number[] {
  return pages.flatMap((p, i) => (emptyAreaRatio(p) >= threshold ? [i] : []));
}

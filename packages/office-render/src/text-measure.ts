// Text measurement shared by the deck compiler (office-compile) and the file
// preview: per-glyph advance widths for Arial-class fonts and a greedy word
// wrap. The preview measures a finished file with the same numbers the
// compiler used to fit it, so both agree on what fits.

/** Average advance width of Hungarian body text in em for Arial-class fonts (measured 0.40-0.45 in LibreOffice renders; 0.46 keeps a margin). */
export const AVG_CHAR_EM = 0.46;
/** Line height in em of single-spaced text. */
export const LINE_EM = 1.2;

/**
 * Advance width of one character in em for Arial-class fonts: figures and
 * capitals are wider than the 0.46 running-text average (Arial digits are
 * 0.556 em), so a date or an amount measured at the average comes out short
 * and LibreOffice breaks it at the hyphen.
 */
export function charEm(ch: string): number {
  if (/[0-9]/.test(ch)) return 0.56;
  if (/\p{Lu}/u.test(ch)) return 0.68;
  return AVG_CHAR_EM;
}

/** Estimated set width in inches of the longest line of `text` (`word: true`: of its longest word). */
export function textWidth(text: string, fontPt: number, word = false): number {
  const parts = word ? text.split(/\s+/) : text.split("\n");
  const em = Math.max(0, ...parts.map((p) => [...p].reduce((a, ch) => a + charEm(ch), 0)));
  return (em * fontPt) / 72;
}

/**
 * Set width in inches of a one-line figure with its unit (a stat value). Spaces
 * and the narrow punctuation are 0.278 em in Arial regular and bold alike; at
 * the running average "1,24 mil. €" came out 20% wide and warned although LO
 * set it on one line. Running text and table cells keep `charEm` as is: the
 * narrow widths there let a table outgrow its frame (layout-stress, +7 pt).
 */
export function figureWidth(text: string, fontPt: number): number {
  const em = [...text].reduce((a, ch) => a + (/[ .,:;'\u2019]/.test(ch) ? 0.28 : charEm(ch)), 0);
  return (em * fontPt) / 72;
}

/** Bold Arial-class glyphs set ~8% wider than the regular widths `charEm` gives. */
export const BOLD_WIDTH = 1.08;

/**
 * Greedy word wrap on per-glyph widths (`charEm`); returns the number of lines.
 * The line capacity is quantised to whole 0.46 em characters, so running
 * lower-case text wraps exactly as the old character-count estimate did; words
 * with figures and capitals now count their real width (an all-caps cover
 * title came out one line short and the subtitle was set over its third line).
 * Spaces count at the running average, which keeps a margin.
 */
export function wrappedLines(text: string, widthIn: number, fontPt: number, bold = false): number {
  const capacity = Math.max(1, Math.floor((widthIn * 72) / (fontPt * AVG_CHAR_EM))) * AVG_CHAR_EM;
  const scale = bold ? BOLD_WIDTH : 1;
  const eps = 1e-9;
  let lines = 0;
  for (const para of text.split("\n")) {
    let line = 0;
    lines++;
    for (const word of para.split(/\s+/).filter(Boolean)) {
      const em = [...word].reduce((a, ch) => a + charEm(ch), 0) * scale;
      const place = () => {
        // A word wider than the line wraps mid-word.
        const extra = Math.max(0, Math.ceil(em / capacity - eps) - 1);
        lines += extra;
        line = em - extra * capacity;
      };
      if (line === 0) place();
      else if (line + AVG_CHAR_EM + em <= capacity + eps) line += AVG_CHAR_EM + em;
      else {
        lines++;
        place();
      }
    }
  }
  return lines;
}

/**
 * The lines themselves, for drawing a preview: the same greedy wrap and line
 * capacity as `wrappedLines`, with a word wider than the line cut where it
 * reaches the edge.
 */
export function breakLines(text: string, widthIn: number, fontPt: number, bold = false): string[] {
  const capacity = Math.max(1, Math.floor((widthIn * 72) / (fontPt * AVG_CHAR_EM))) * AVG_CHAR_EM;
  const scale = bold ? BOLD_WIDTH : 1;
  const emOf = (s: string) => [...s].reduce((a, ch) => a + charEm(ch), 0) * scale;
  const out: string[] = [];
  for (const para of text.split("\n")) {
    let line = "";
    let used = 0;
    for (const word of para.split(/\s+/).filter(Boolean)) {
      const em = emOf(word);
      if (used > 0 && used + AVG_CHAR_EM + em <= capacity + 1e-9) {
        line += ` ${word}`;
        used += AVG_CHAR_EM + em;
        continue;
      }
      if (used > 0) out.push(line);
      line = "";
      used = 0;
      for (const ch of word) {
        const w = charEm(ch) * scale;
        if (used > 0 && used + w > capacity + 1e-9) {
          out.push(line);
          line = "";
          used = 0;
        }
        line += ch;
        used += w;
      }
    }
    out.push(line);
  }
  return out;
}

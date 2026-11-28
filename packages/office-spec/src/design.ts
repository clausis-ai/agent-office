// One default design system for every format the compilers write: one palette,
// one type scale per format and one spacing scale. Workbooks, decks and
// documents take their colours from here, so a deck and the workbook behind it
// read as one set. docs/design.md explains the choices.

/** Colours as 6-digit hex, no `#`. */
export const PALETTE = {
  /** Body text. */
  ink: "1F2937",
  /** Headings, header bands, cover slides: a dark blue that prints well and reads as business. */
  accent: "1F3A5F",
  /** Highlights and the second series of a chart. */
  accent2: "C2410C",
  /** Captions, notes, footers, axis labels. */
  muted: "6B7280",
  /** Hairlines and table grid. */
  rule: "D1D5DB",
  /** Tinted card and panel fill (the accent at about 7%). */
  surface: "EEF2F7",
  /** Text on the accent. */
  onAccent: "FFFFFF",
  /** Placeholders on a light background: bold dark red text, no fill (7.8:1 on white). */
  placeholder: "A4161A",
  /** Placeholders on a dark background (cover slides, header bands): light coral (6.8:1 on the accent). */
  placeholderOnDark: "FFB4A9",
  /** Good and bad markers (status, plus and minus badges). */
  positive: "15803D",
  negative: "B91C1C",
  caution: "B45309",
  /** Workbook input cells: blue text on a pale yellow fill (the finance convention). */
  inputText: "0000FF",
  inputFill: "FFF2CC",
} as const;

/**
 * The font every format uses when the spec names none. Calibri ships with
 * Microsoft Office on Windows and Mac. LibreOffice on Linux sets it in Carlito
 * (Debian and Ubuntu: fonts-crosextra-carlito), which has the same advance
 * widths, so a line breaks in the same place in every app and the fit checks
 * measure what the reader sees.
 */
export const FONT_FAMILY = "Calibri";

/** Type scale in points, per format. */
export const TYPE_SCALE = {
  deck: { cover: 40, section: 36, title: 32, body: 20, card: 18, caption: 14, footer: 10 },
  document: { title: 24, h1: 15, h2: 12.5, h3: 11, body: 11, table: 10, small: 9 },
  workbook: { title: 15, body: 11, note: 10 },
} as const;

/** Spacing scale. Documents in twips (1/20 pt), decks in inches. */
export const SPACING_SCALE = {
  document: { after: 120, listAfter: 60, line: 240, headingBefore: 260, headingAfter: 80, titleAfter: 80, cellX: 110, cellY: 70 },
  deck: { gap: 0.25, pad: 0.25 },
} as const;

/** Relative luminance (WCAG) of a 6-digit hex colour. */
export function luminance(hex: string): number {
  const ch = [0, 2, 4].map((i) => {
    const v = Number.parseInt(hex.slice(i, i + 2), 16) / 255;
    return v <= 0.03928 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4;
  });
  return 0.2126 * ch[0]! + 0.7152 * ch[1]! + 0.0722 * ch[2]!;
}

/** The placeholder colour that reads on a background (or on text of a given colour: light text means a dark background). */
export function placeholderColorOn(background: string): string {
  return luminance(background) < 0.25 ? PALETTE.placeholderOnDark : PALETTE.placeholder;
}

import { z } from "zod";

// StyleProfile: what one Office file looks like and how its text is written,
// as plain JSON. Version 1. Every visual field comes from the file's own parts
// (theme, styles, masters, page setup); every writing field is a count over
// its visible text, computed with the heuristics in `writing.ts`. A field the
// file does not show is null or absent, never a guess.

const Hex = z.string().regex(/^[0-9A-F]{6}$/);

export const ThemeColorsSchema = z
  .object({
    dk1: Hex.nullable(),
    lt1: Hex.nullable(),
    dk2: Hex.nullable(),
    lt2: Hex.nullable(),
    accent1: Hex.nullable(),
    accent2: Hex.nullable(),
    accent3: Hex.nullable(),
    accent4: Hex.nullable(),
    accent5: Hex.nullable(),
    accent6: Hex.nullable(),
    hlink: Hex.nullable(),
  })
  .strict();
export type ThemeColors = z.infer<typeof ThemeColorsSchema>;

export const ThemeSchema = z
  .object({
    name: z.string().nullable(),
    colors: ThemeColorsSchema,
    /** Heading (major) and body (minor) Latin fonts. */
    fonts: z.object({ major: z.string().nullable(), minor: z.string().nullable() }).strict(),
  })
  .strict();
export type Theme = z.infer<typeof ThemeSchema>;

/** One text style: a Word paragraph style, or a slide master's title/body level 1. */
export const TextStyleSchema = z
  .object({
    /** Style id in the file (Word) or `title` / `body` (slide master). */
    id: z.string(),
    name: z.string().nullable(),
    /** What the style is used for: title, heading1..heading6, subtitle, body, caption, listBullet, listNumber, other. */
    role: z.string(),
    font: z.string().nullable(),
    sizePt: z.number().nullable(),
    bold: z.boolean().nullable(),
    italic: z.boolean().nullable(),
    allCaps: z.boolean().nullable(),
    color: Hex.nullable(),
    spaceBeforePt: z.number().nullable(),
    spaceAfterPt: z.number().nullable(),
    /** Line spacing as a multiple of single (1.15 = 115%), when set as auto spacing. */
    lineSpacing: z.number().nullable(),
  })
  .strict();
export type TextStyle = z.infer<typeof TextStyleSchema>;

export const ListStyleSchema = z
  .object({
    /** "bullet", "decimal", "lowerLetter", "upperRoman" ... (Word numFmt). */
    format: z.string(),
    /** The level text, e.g. "•", "%1.", "%1.%2". */
    text: z.string(),
    color: Hex.nullable(),
    font: z.string().nullable(),
    /** Paragraph style that carries this list, when one does. */
    style: z.string().nullable(),
  })
  .strict();

export const DocumentLookSchema = z
  .object({
    page: z
      .object({
        /** "A4", "Letter", "Legal", "A5" or "custom". */
        size: z.string(),
        orientation: z.enum(["portrait", "landscape"]),
        widthMm: z.number(),
        heightMm: z.number(),
        marginsMm: z.object({ top: z.number(), right: z.number(), bottom: z.number(), left: z.number() }).strict(),
      })
      .strict()
      .nullable(),
    /** The document defaults (docDefaults + Normal). */
    body: TextStyleSchema.nullable(),
    styles: z.array(TextStyleSchema),
    header: z.object({ text: z.string(), pattern: z.string() }).strict().nullable(),
    footer: z.object({ text: z.string(), pattern: z.string() }).strict().nullable(),
    table: z
      .object({ style: z.string().nullable(), headerFill: Hex.nullable(), headerBold: z.boolean().nullable(), borders: z.string().nullable() })
      .strict()
      .nullable(),
    lists: z.object({ bullet: ListStyleSchema.nullable(), number: ListStyleSchema.nullable() }).strict(),
    /** Headings carry Word numbering (outline numbering on the heading styles or paragraphs). */
    numberedHeadings: z.boolean(),
  })
  .strict();
export type DocumentLook = z.infer<typeof DocumentLookSchema>;

export const PlaceholderSchema = z
  .object({
    /** ph type: title, ctrTitle, subTitle, body, obj, dt, ftr, sldNum, pic, chart, tbl ... ("body" when absent). */
    type: z.string(),
    idx: z.number().nullable(),
    name: z.string().nullable(),
    /** Geometry in inches; null when the layout inherits it and the master has none. */
    box: z.object({ x: z.number(), y: z.number(), w: z.number(), h: z.number() }).strict().nullable(),
  })
  .strict();

export const DeckLookSchema = z
  .object({
    slideSize: z.object({ widthIn: z.number(), heightIn: z.number(), aspect: z.string() }).strict(),
    /** Solid master background, resolved through the colour map; null for pictures and gradients. */
    background: Hex.nullable(),
    backgroundKind: z.enum(["solid", "gradient", "picture", "pattern", "none"]),
    /** Main text colour (the master's tx1 mapping). */
    text: Hex.nullable(),
    title: TextStyleSchema.nullable(),
    body: TextStyleSchema.nullable(),
    layouts: z.array(
      z
        .object({
          name: z.string().nullable(),
          /** Layout type attribute: title, obj, secHead, twoObj, titleOnly, blank, cust ... */
          type: z.string().nullable(),
          placeholders: z.array(PlaceholderSchema),
          /** The layout has its own background. */
          ownBackground: z.boolean(),
        })
        .strict(),
    ),
    /** Colours the file's charts use for their series, in order of first use. */
    chartColors: z.array(Hex),
  })
  .strict();
export type DeckLook = z.infer<typeof DeckLookSchema>;

export const WorkbookLookSchema = z
  .object({
    defaultFont: z.object({ name: z.string().nullable(), sizePt: z.number().nullable(), color: Hex.nullable() }).strict(),
    /** The first row of the first visible sheet that reads as a header. */
    headerRow: z
      .object({ bold: z.boolean(), italic: z.boolean(), fontColor: Hex.nullable(), fill: Hex.nullable(), border: z.string().nullable() })
      .strict()
      .nullable(),
    /** Number format codes the cells use, most used first. */
    numberFormats: z.array(z.string()),
    /** Column widths in characters over all sheets with set widths. */
    columnWidths: z.object({ min: z.number(), median: z.number(), max: z.number(), count: z.number() }).strict().nullable(),
    /** Named cell styles other than Normal. */
    cellStyles: z.array(z.string()),
    tableStyles: z.array(z.string()),
    chartColors: z.array(Hex),
  })
  .strict();
export type WorkbookLook = z.infer<typeof WorkbookLookSchema>;

export const TermSchema = z.object({ term: z.string(), count: z.number() }).strict();

export const WritingProfileSchema = z
  .object({
    /** BCP 47 tag the profile settles on: the detected language when the text is clear, else the declared one, else "und". */
    lang: z.string(),
    declaredLang: z.string().nullable(),
    detectedLang: z.string().nullable(),
    /** True when the English-only heuristics (passive, register, terms) ran. */
    englishHeuristics: z.boolean(),
    words: z.number(),
    sentences: z.number(),
    sentenceWords: z.object({ mean: z.number(), median: z.number(), p90: z.number() }).strict().nullable(),
    /** Share of sentences with a passive construction (English only). */
    passiveShare: z.number().nullable(),
    /** Counts per 1 000 words (English only). */
    register: z
      .object({
        we: z.number(),
        you: z.number(),
        i: z.number(),
        contractions: z.number(),
        formalMarkers: z.number(),
        /** Summary: "formal", "neutral" or "informal". */
        tone: z.enum(["formal", "neutral", "informal"]),
      })
      .strict()
      .nullable(),
    headings: z
      .object({
        count: z.number(),
        case: z.enum(["sentence", "title", "upper", "mixed"]).nullable(),
        /** "none", "decimal" (1, 2), "outline" (1.1), "roman", "letter". */
        numbering: z.enum(["none", "decimal", "outline", "roman", "letter"]),
        endPunctuation: z.boolean(),
      })
      .strict(),
    bullets: z
      .object({
        count: z.number(),
        form: z.enum(["fragment", "sentence", "mixed"]).nullable(),
        endPunctuation: z.enum(["period", "semicolon", "none", "mixed"]).nullable(),
        meanWords: z.number().nullable(),
      })
      .strict(),
    /** Frequent terms and phrases, names, numbers and e-mail addresses left out (English only). */
    terms: z.array(TermSchema).nullable(),
    /** Date patterns seen, e.g. "D Month YYYY", "YYYY-MM-DD", "DD.MM.YYYY". */
    dateFormats: z.array(z.string()),
    /** Number patterns seen, e.g. "1,234.5", "1.234,5", "1 234,5", "12%", "12 %". */
    numberFormats: z.array(z.string()),
    /** Terms the text should not use. Empty after extraction; a caller may fill it. */
    avoid: z.array(z.string()),
  })
  .strict();
export type WritingProfile = z.infer<typeof WritingProfileSchema>;

export const STYLE_PROFILE_VERSION = 1;

export const StyleProfileSchema = z
  .object({
    version: z.literal(STYLE_PROFILE_VERSION),
    kind: z.enum(["docx", "pptx", "xlsx"]),
    theme: ThemeSchema.nullable(),
    document: DocumentLookSchema.optional(),
    deck: DeckLookSchema.optional(),
    workbook: WorkbookLookSchema.optional(),
    writing: WritingProfileSchema,
  })
  .strict();
export type StyleProfile = z.infer<typeof StyleProfileSchema>;

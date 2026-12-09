import { z } from "zod";
import { HexColorSchema, LocaleSchema, SpecIdSchema } from "./common";
import { FONT_FAMILY, PALETTE } from "./design";

// DeckSpec: what the model emits for a .pptx deliverable. The model picks a slide
// kind and fills its slots; layout, spacing and the size ladder belong to the
// compiler, so a deck cannot drift off-grid. Text caps here are hard limits;
// the softer fit limits are warnings in `checkDeckSpec`.

const TitleText = z.string().min(1).max(120).describe("Sentence case: capital on the first word and on names only");
const BodyText = z.string().min(1).max(400);

export const BulletSchema = z.union([
  BodyText,
  z
    .object({ text: BodyText, level: z.number().int().min(0).max(2).default(0) })
    .strict(),
]);
export type Bullet = z.infer<typeof BulletSchema>;

export const DeckThemeSchema = z
  .object({
    headFont: z.string().min(1).max(64).default(FONT_FAMILY),
    bodyFont: z.string().min(1).max(64).default(FONT_FAMILY),
    colors: z
      .object({
        ink: HexColorSchema.default(PALETTE.ink).describe("Main text colour"),
        paper: HexColorSchema.default("FFFFFF").describe("Slide background"),
        accent: HexColorSchema.default(PALETTE.accent).describe("Primary accent, chosen from the topic"),
        accent2: HexColorSchema.default(PALETTE.accent2).describe("Secondary accent for charts and highlights"),
        muted: HexColorSchema.default(PALETTE.muted).describe("Captions, footers, axis labels"),
      })
      .strict()
      .prefault({}),
  })
  .strict();
export type DeckTheme = z.output<typeof DeckThemeSchema>;

export const ImageRefSchema = z
  .object({
    src: z
      .string()
      .min(1)
      .describe("data: URI (PNG, JPEG, GIF or SVG), https URL, a file path or an asset id the caller resolves (asset:<id>)"),
    alt: z.string().min(1).max(255).describe("Alt text, required for accessibility"),
    fit: z.enum(["contain", "cover"]).optional().describe("contain (default) shows the whole image; cover fills the frame and crops the edges"),
  })
  .strict();

/** A bundled icon name (see DECK_ICONS) or an SVG data URI the caller gives. */
export const IconSchema = z.string().min(1).max(100_000).describe("Icon name, e.g. chart, users, clock, check; or a data:image/svg+xml URI");

/** Names of the icons bundled with the deck compiler. */
export const DECK_ICONS = [
  "arrow-down", "arrow-right", "arrow-up", "award", "briefcase", "building", "calendar", "chart", "check", "clock",
  "cloud", "coins", "file", "flag", "gauge", "globe", "heart", "lightbulb", "lock", "mail", "map-pin", "megaphone",
  "package", "percent", "phone", "rocket", "search", "settings", "shield", "shopping-cart", "star", "target", "truck",
  "user", "users", "wallet", "wrench", "x",
] as const;

export const DeckChartSchema = z
  .object({
    type: z.enum(["column", "bar", "line", "area", "pie", "doughnut", "waterfall"]).describe("waterfall: one series, the start value then the changes, drawn as stacked columns"),
    stacked: z.union([z.boolean(), z.literal("percent")]).optional().describe("true stacks; \"percent\" stacks to 100%"),
    categories: z.array(z.string().max(60)).min(1).max(24),
    series: z
      .array(
        z
          .object({
            name: z.string().min(1).max(60),
            values: z.array(z.number().nullable()).min(1).max(24),
            type: z.enum(["column", "line"]).optional().describe("Combo chart: this series as columns or a line"),
            secondaryAxis: z.boolean().optional().describe("Plot on a second value axis on the right"),
            color: HexColorSchema.optional().describe("This series' colour (hex, e.g. 1F6BFF); default from the theme"),
          })
          .strict(),
      )
      .min(1)
      .max(6),
    totalLast: z.boolean().optional().describe("waterfall: the last value is a total bar, not a change"),
    numFmt: z.string().max(64).optional().describe("Value axis/label format, e.g. #,##0 or 0%"),
    secondaryNumFmt: z
      .string()
      .max(64)
      .optional()
      .describe("Format of the second value axis (series with secondaryAxis), e.g. 0% for a rate beside amounts; default numFmt"),
    unit: z.string().max(30).optional().describe("Unit shown in the axis title, e.g. USD thousands"),
    showValues: z.boolean().optional(),
  })
  .strict();
export type DeckChartSpec = z.infer<typeof DeckChartSchema>;

const slideBase = {
  id: SpecIdSchema.optional(),
  notes: z.string().max(4000).optional().describe("Speaker notes"),
};

export const TitleSlideSchema = z
  .object({ ...slideBase, kind: z.literal("title"), title: TitleText, subtitle: BodyText.optional() })
  .strict();

export const SectionSlideSchema = z
  .object({ ...slideBase, kind: z.literal("section"), title: TitleText, subtitle: BodyText.optional() })
  .strict();

export const BulletsSlideSchema = z
  .object({
    ...slideBase,
    kind: z.literal("bullets"),
    title: TitleText,
    bullets: z.array(BulletSchema).min(1).max(10),
  })
  .strict();

const ColumnSchema = z
  .object({
    heading: z.string().max(80).optional(),
    bullets: z.array(BulletSchema).min(1).max(8),
    tone: z.enum(["positive", "negative", "neutral"]).optional().describe("A + or - marker before the heading, e.g. what worked / what did not"),
  })
  .strict();

export const TwoColumnSlideSchema = z
  .object({ ...slideBase, kind: z.literal("twoColumn"), title: TitleText, left: ColumnSchema, right: ColumnSchema })
  .strict();

export const TableSlideSchema = z
  .object({
    ...slideBase,
    kind: z.literal("table"),
    title: TitleText,
    columns: z.array(z.string().max(60)).min(1).max(8),
    rows: z.array(z.array(z.union([z.string().max(120), z.number(), z.null()]))).min(1).max(15),
    align: z.array(z.enum(["left", "center", "right"])).optional().describe("Per-column alignment; numbers default right"),
    highlightLastRow: z.boolean().optional().describe("Emphasise a totals row"),
    total: z
      .union([z.boolean(), z.string().min(1).max(40)])
      .optional()
      .describe("Adds a totals row the compiler computes: figure columns summed, a placeholder column gets [[Total <column>]]. A string is the row label"),
    currency: z.string().min(1).max(8).optional().describe("Money columns: ISO code (EUR, USD) or symbol; number cells show it in the deck language's format, e.g. €1,200"),
    note: z.string().min(1).max(200).optional().describe("One short line under the table: the main message, source or assumption"),
  })
  .strict();

export const ChartSlideSchema = z
  .object({
    ...slideBase,
    kind: z.literal("chart"),
    title: TitleText,
    chart: DeckChartSchema,
    takeaway: BodyText.optional().describe("One sentence: what the chart shows"),
    stats: z
      .array(z.object({ value: z.string().min(1).max(16), caption: z.string().min(1).max(120) }).strict())
      .min(1)
      .max(3)
      .optional()
      .describe("Up to 3 key figures shown as cards beside the chart, e.g. the gap to target"),
  })
  .strict();

export const StatSlideSchema = z
  .object({
    ...slideBase,
    kind: z.literal("stat"),
    title: TitleText,
    stats: z
      .array(z.object({ value: z.string().min(1).max(16), caption: z.string().min(1).max(120), icon: IconSchema.optional() }).strict())
      .min(1)
      .max(4),
  })
  .strict();

export const ImageTextSlideSchema = z
  .object({
    ...slideBase,
    kind: z.literal("imageText"),
    title: TitleText,
    image: ImageRefSchema,
    imageSide: z.enum(["left", "right"]).default("right"),
    body: BodyText.optional(),
    bullets: z.array(BulletSchema).max(6).optional(),
  })
  .strict();

export const TimelineSlideSchema = z
  .object({
    ...slideBase,
    kind: z.literal("timeline"),
    title: TitleText,
    steps: z
      .array(
        z
          .object({
            label: z.string().min(1).max(24).describe("Date or phase, e.g. Q4 2026"),
            title: z.string().min(1).max(60),
            body: z.string().max(160).optional(),
            icon: IconSchema.optional(),
          })
          .strict(),
      )
      .min(2)
      .max(6),
  })
  .strict();

/** A labelled fact on a card or decision: "Owner: Finance lead", "Impact: High". */
export const FieldSchema = z
  .object({ label: z.string().min(1).max(30), value: z.string().min(1).max(120) })
  .strict();

export const CardSchema = z
  .object({
    title: z.string().min(1).max(80),
    body: z.string().max(200).optional(),
    fields: z.array(FieldSchema).max(4).optional().describe("Labelled facts, e.g. Owner, Due, Status, Impact, Likelihood, Mitigation"),
    tone: z.enum(["positive", "negative", "caution", "neutral"]).optional().describe("Marker colour and sign: positive +, negative -, caution !; default a number"),
  })
  .strict();

export const CardsSlideSchema = z
  .object({
    ...slideBase,
    kind: z.literal("cards"),
    title: TitleText,
    cards: z.array(CardSchema).min(2).max(6),
    layout: z.enum(["row", "list"]).optional().describe("row: cards side by side (2-4 short cards); list: one band per card. Default from the content"),
    numbered: z.boolean().optional().describe("false: no number badge, for cards that are not a sequence or ranking (team members, options); a tone still shows its marker. Default true"),
  })
  .strict()
  .describe("Risks (Impact, Likelihood, Mitigation), next steps (Owner, Due), a summary of 3-5 messages, what worked and what did not");

export const DecisionSlideSchema = z
  .object({
    ...slideBase,
    kind: z.literal("decision"),
    title: TitleText,
    ask: z.string().min(1).max(200).describe("What the audience is asked to decide, one sentence"),
    fields: z.array(FieldSchema).min(1).max(5).describe("Cost or impact, recommendation, owner, deadline: one labelled line each"),
  })
  .strict();

export const QuoteSlideSchema = z
  .object({
    ...slideBase,
    kind: z.literal("quote"),
    title: z.string().max(120).default("").describe("Optional small heading above the quote"),
    quote: z.string().min(1).max(300),
    attribution: z.string().max(80).optional().describe("Who said it, as the person gave it"),
    role: z.string().max(80).optional(),
  })
  .strict();

export const AgendaSlideSchema = z
  .object({
    ...slideBase,
    kind: z.literal("agenda"),
    title: TitleText,
    items: z
      .array(z.union([z.string().min(1).max(80), z.object({ title: z.string().min(1).max(80), detail: z.string().max(120).optional(), icon: IconSchema.optional() }).strict()]))
      .min(2)
      .max(8),
    current: z.number().int().min(0).max(7).optional().describe("0-based item to highlight, for an agenda shown between sections"),
  })
  .strict();

export const ComparisonSlideSchema = z
  .object({
    ...slideBase,
    kind: z.literal("comparison"),
    title: TitleText,
    options: z.array(z.string().min(1).max(40)).min(2).max(4).describe("What is compared, one column each"),
    rows: z
      .array(z.object({ criterion: z.string().min(1).max(60), values: z.array(z.union([z.string().max(60), z.boolean(), z.null()])) }).strict())
      .min(1)
      .max(8)
      .describe("true and false show as a tick and a cross"),
    highlight: z.number().int().min(0).max(3).optional().describe("0-based option to emphasise (the recommendation)"),
  })
  .strict();

export const KpiSlideSchema = z
  .object({
    ...slideBase,
    kind: z.literal("kpis"),
    title: TitleText,
    items: z
      .array(
        z
          .object({
            value: z.string().min(1).max(16),
            label: z.string().min(1).max(60),
            delta: z.string().max(16).optional().describe("Change, e.g. +12% or -3"),
            trend: z.enum(["up", "down", "flat"]).optional().describe("Arrow and colour of the delta"),
            good: z.enum(["up", "down"]).optional().describe("Which direction is good news; default up"),
            icon: IconSchema.optional(),
          })
          .strict(),
      )
      .min(2)
      .max(8),
  })
  .strict();

export const ClosingSlideSchema = z
  .object({
    ...slideBase,
    kind: z.literal("closing"),
    title: TitleText,
    subtitle: BodyText.optional(),
    contact: z.string().max(200).optional(),
  })
  .strict();

export const SlideSchema = z.discriminatedUnion("kind", [
  TitleSlideSchema,
  SectionSlideSchema,
  BulletsSlideSchema,
  TwoColumnSlideSchema,
  TableSlideSchema,
  ChartSlideSchema,
  StatSlideSchema,
  ImageTextSlideSchema,
  TimelineSlideSchema,
  ClosingSlideSchema,
  CardsSlideSchema,
  DecisionSlideSchema,
  QuoteSlideSchema,
  AgendaSlideSchema,
  ComparisonSlideSchema,
  KpiSlideSchema,
]);
export type SlideSpec = z.output<typeof SlideSchema>;
export type SlideKind = SlideSpec["kind"];

export const DeckSpecSchema = z
  .object({
    version: z.literal(1).default(1),
    lang: LocaleSchema.default("en-US"),
    title: z.string().min(1).max(200).describe("Deck title in sentence case, e.g. 'Q3 results'"),
    author: z.string().max(200).optional(),
    company: z.string().max(200).optional(),
    aspect: z.enum(["16:9", "4:3"]).default("16:9"),
    theme: DeckThemeSchema.prefault({}),
    footer: z.string().max(120).optional(),
    slideNumbers: z.boolean().default(true),
    slides: z.array(SlideSchema).min(1).max(60),
  })
  .strict();

export type DeckSpec = z.output<typeof DeckSpecSchema>;
export type DeckSpecInput = z.input<typeof DeckSpecSchema>;

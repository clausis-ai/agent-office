// Design rules for generated Office files, in our own words. One catalogue
// feeds the spec checks, the look-and-fix review checklist and the human
// reference docs/design-rules.md (a test keeps the ids in step).

import { LONG_ITEM_WORDS } from "./prose";

export type OfficeFormat = "workbook" | "deck" | "document";

/**
 * Who can catch a broken rule: `spec` = `checkWorkbookSpec`/`checkDeckSpec`
 * before compiling, `render` = the render/recalc toolkit after compiling,
 * `vision` = the reviewer looking at rendered pages, `scorecard` = counted by
 * `proseStats` in the eval scorecards only (never sent to a reviser).
 */
export type RuleCheck = "spec" | "render" | "vision" | "scorecard";

export interface DesignRule {
  id: string;
  format: OfficeFormat;
  title: string;
  /** Imperative, addressed to the model writing the spec. */
  rule: string;
  checkedBy: readonly RuleCheck[];
}

export const DESIGN_RULES: readonly DesignRule[] = [
  // Workbooks
  {
    id: "W1",
    format: "workbook",
    title: "Live formulas",
    rule: "Every number derived from other numbers is a formula. Never type a result you computed yourself; the recalculation fills the values.",
    checkedBy: ["spec", "render"],
  },
  {
    id: "W2",
    format: "workbook",
    title: "Assumptions in labelled cells",
    rule: "Formulas reference input cells or defined names, never constants typed into the formula; only 0, 1, 12 and 100 may appear as literals. Collect the inputs (rates, prices, volumes, dates) on an assumptions sheet or in a block at the top, one per row, with the name and unit written to the left of the value.",
    checkedBy: ["spec", "vision"],
  },
  {
    id: "W3",
    format: "workbook",
    title: "Colour by role",
    rule: "Mark each cell with its role: input (shown blue), calc (black), link to another sheet (green), header, label, total, note. Do not set font colours by hand for these; the role carries the convention.",
    checkedBy: ["spec", "vision"],
  },
  {
    id: "W4",
    format: "workbook",
    title: "Formats on every number",
    rule: "Give every numeric cell or table column a number format: money with its currency, percentages as 0.0%, dates as ISO YYYY-MM-DD strings under a date format (stored as real dates), counts as #,##0. Numbers are JSON numbers, never formatted text.",
    checkedBy: ["spec", "vision"],
  },
  {
    id: "W5",
    format: "workbook",
    title: "Formula syntax",
    rule: "English function names (SUM, IF, XLOOKUP), comma argument separators, sheet names with spaces or accents in single quotes ('Sales 2026'!B3). Every referenced sheet and name must exist in the spec.",
    checkedBy: ["spec", "render"],
  },
  {
    id: "W6",
    format: "workbook",
    title: "Clean recalculation",
    rule: "After recalculation no cell shows #REF!, #DIV/0!, #NAME?, #VALUE! or #N/A. When a divisor can be blank or zero, test it with IF before dividing, for example IF(B4=0,0,B3/B4). Use IFERROR only where a blank is the honest answer, never to hide a broken reference.",
    checkedBy: ["render"],
  },
  {
    id: "W7",
    format: "workbook",
    title: "One purpose per sheet",
    rule: "Order sheets as the reader needs them (summary, inputs, calculations, data). Lists of records are tables with a header row, frozen panes and, where it helps, a totals row. Merges only for titles, never inside data.",
    checkedBy: ["spec", "vision"],
  },
  {
    id: "W8",
    format: "workbook",
    title: "Native charts with a point",
    rule: "Charts are native charts over cell ranges, one message each, with a title that states the point and a value-axis number format. Place them beside the data, not on top of it.",
    checkedBy: ["spec", "vision"],
  },
  {
    id: "W9",
    format: "workbook",
    title: "No invented data",
    rule: "Use only figures from the brief, the attached files or tool results. A missing input stays an empty input cell with a note saying what is needed; never a plausible guess.",
    checkedBy: ["vision"],
  },

  {
    id: "W10",
    format: "workbook",
    title: "Plain labels and notes",
    rule: "Sheet names, headers and labels are short noun phrases; a note or chart title is one plain sentence. Sentence case (only the first word and proper names capitalised) unless the language capitalises nouns. No filler or stock phrases, no em dashes.",
    checkedBy: ["scorecard"],
  },

  // Decks
  {
    id: "D1",
    format: "deck",
    title: "One message per slide",
    rule: "Each slide makes one point and its title says it as a short sentence (the takeaway, not a topic label). Detail that does not serve the point goes to the speaker notes.",
    checkedBy: ["spec", "vision"],
  },
  {
    id: "D2",
    format: "deck",
    title: "Pick the slide kind for the content",
    rule: "Numbers become a chart or stat slide, a sequence becomes a timeline, a comparison becomes two columns or a table. Plain bullet slides stay a minority of the deck, and never more than two follow each other.",
    checkedBy: ["vision"],
  },
  {
    id: "D3",
    format: "deck",
    title: "Room to breathe",
    rule: "Stay inside the density limits below. When content does not fit, split the slide or move detail to the notes; the compiler shrinks text only as a last resort.",
    checkedBy: ["spec", "render"],
  },
  {
    id: "D4",
    format: "deck",
    title: "Palette from the topic",
    rule: "Choose theme.accent from the subject or the company's brand (finance: deep blue or green, health: teal, energy: amber), one dominant accent plus accent2 for contrast in charts. Dark ink on light paper unless the brief asks otherwise; text contrast at least 4.5:1. No gradients.",
    checkedBy: ["render", "vision"],
  },
  {
    id: "D5",
    format: "deck",
    title: "Charts carry the numbers",
    rule: "When you have a series of numbers, show a native chart with a one-sentence takeaway instead of describing the trend in bullets. Put the unit in chart.unit and a number format in chart.numFmt.",
    checkedBy: ["vision"],
  },
  {
    id: "D6",
    format: "deck",
    title: "Deck structure",
    rule: "Open with a title slide, use section slides in decks longer than eight slides, close with next steps or a clear ask. The story runs situation, insight, recommendation.",
    checkedBy: ["spec", "vision"],
  },
  {
    id: "D7",
    format: "deck",
    title: "Tables stay small",
    rule: "Tables only for genuinely tabular data, numbers right-aligned; a table of amounts sets total: true (the compiler adds the totals row) and currency. Larger tables belong in a spreadsheet, not on a slide.",
    checkedBy: ["spec", "vision"],
  },
  {
    id: "D8",
    format: "deck",
    title: "No placeholders, no invented facts",
    rule: "No lorem ipsum, TBD, XX or bracketed fill-ins. Figures come only from the brief, attachments or tool results. Images only from provided assets, each with alt text.",
    checkedBy: ["vision"],
  },
  {
    id: "D9",
    format: "deck",
    title: "Layout belongs to the compiler",
    rule: "Choose slide kinds and fill their slots. Do not try to set positions, font sizes or spacing; the compiler places everything on one grid and size ladder.",
    checkedBy: ["spec"],
  },

  {
    id: "D10",
    format: "deck",
    title: "Plain business prose",
    rule: "Write like a colleague briefing the owner: short concrete sentences, active verbs, the same term for the same thing throughout. No filler or stock phrases that add no information. Titles in sentence case (only the first word and proper names capitalised) unless the language capitalises nouns. No em dashes; use a comma, colon or en dash. Bullets are phrases, not paragraphs.",
    checkedBy: ["scorecard"],
  },

  // Word documents (default, non-template path)
  {
    id: "P1",
    format: "document",
    title: "Real structure",
    rule: "Headings form a strict hierarchy (no skipped levels), lists and clause numbering are real Word numbering, not typed numbers.",
    checkedBy: ["spec", "render", "vision"],
  },
  {
    id: "P2",
    format: "document",
    title: "Clean pages",
    rule: "No empty pages, no lone heading at the bottom of a page, tables fit the page width, one body font throughout.",
    checkedBy: ["spec", "render", "vision"],
  },
  {
    id: "P3",
    format: "document",
    title: "Finished text",
    rule: "No placeholder text or bracketed fill-ins unless the brief asks for a template; dates and amounts in the document's locale.",
    checkedBy: ["spec", "vision"],
  },
  {
    id: "P4",
    format: "document",
    title: "Plain business prose",
    rule: `Short concrete sentences, active verbs, the same term for the same thing throughout; no filler or stock phrases that add no information. Headings in sentence case unless the language capitalises nouns. No em dashes. A list item is a phrase or one sentence of at most ${LONG_ITEM_WORDS} words, never a paragraph.`,
    checkedBy: ["scorecard"],
  },
];

export function rulesFor(format: OfficeFormat): DesignRule[] {
  return DESIGN_RULES.filter((r) => r.format === format);
}

/**
 * The fixed checklist the vision reviewer scores rendered pages against: the
 * rules a human eye can judge, numbered by rule id so findings map back.
 */
export function reviewChecklist(format: OfficeFormat): string {
  return rulesFor(format)
    .filter((r) => r.checkedBy.includes("vision"))
    .map((r) => `${r.id} ${r.title}: ${r.rule}`)
    .join("\n");
}

/** Display conventions per locale. Language only: they never imply a jurisdiction's law or tax rates. */
export interface LocaleConventions {
  /** English name of the language every visible string is written in. */
  language: string;
  /** Excel date format code. */
  dateFormat: string;
  /** Default money format when the brief names no currency; `undefined` = ask the brief. */
  moneyFormat?: string;
}

const LOCALE_CONVENTIONS: Record<string, LocaleConventions> = {
  "hu-HU": { language: "Hungarian", dateFormat: "yyyy.mm.dd.", moneyFormat: '#,##0 "Ft"' },
  "cs-CZ": { language: "Czech", dateFormat: "d.m.yyyy", moneyFormat: '#,##0 "Kč"' },
  "sk-SK": { language: "Slovak", dateFormat: "d.m.yyyy", moneyFormat: '#,##0.00 "€"' },
  "pl-PL": { language: "Polish", dateFormat: "dd.mm.yyyy", moneyFormat: '#,##0.00 "zł"' },
  "sl-SI": { language: "Slovenian", dateFormat: "d.m.yyyy", moneyFormat: '#,##0.00 "€"' },
  "hr-HR": { language: "Croatian", dateFormat: "d.m.yyyy.", moneyFormat: '#,##0.00 "€"' },
  "de-DE": { language: "German", dateFormat: "dd.mm.yyyy", moneyFormat: '#,##0.00 "€"' },
  "de-AT": { language: "German", dateFormat: "dd.mm.yyyy", moneyFormat: '#,##0.00 "€"' },
  "ro-RO": { language: "Romanian", dateFormat: "dd.mm.yyyy", moneyFormat: '#,##0.00 "lei"' },
  "bg-BG": { language: "Bulgarian", dateFormat: "dd.mm.yyyy", moneyFormat: '#,##0.00 "€"' },
  "sr-RS": { language: "Serbian", dateFormat: "d.m.yyyy.", moneyFormat: '#,##0 "din."' },
  "en-GB": { language: "English", dateFormat: "dd/mm/yyyy" },
  "en-US": { language: "English", dateFormat: "mm/dd/yyyy" },
};

/** The locale used when none is given or a tag is unknown. */
export const DEFAULT_LOCALE = "en-US";

/** Locales with explicit conventions (the reference doc lists each one). */
export const CONVENTION_LOCALES = Object.keys(LOCALE_CONVENTIONS);

const LANGUAGE_DEFAULT_REGION: Record<string, string> = {
  hu: "hu-HU",
  cs: "cs-CZ",
  sk: "sk-SK",
  pl: "pl-PL",
  sl: "sl-SI",
  hr: "hr-HR",
  de: "de-DE",
  ro: "ro-RO",
  bg: "bg-BG",
  sr: "sr-RS",
  en: "en-US",
};

/**
 * A full BCP 47 tag for a UI locale: `cs` -> `cs-CZ`, `hu-HU` stays, unknown or
 * empty -> `en-US` (the default). The UI language only; never a jurisdiction.
 */
export function localeTag(locale: string | null | undefined): string {
  const raw = (locale ?? "").trim();
  if (!raw) return DEFAULT_LOCALE;
  if (LOCALE_CONVENTIONS[raw]) return raw;
  return LANGUAGE_DEFAULT_REGION[raw.slice(0, 2).toLowerCase()] ?? DEFAULT_LOCALE;
}

/** Conventions for a BCP 47 tag; a bare language (`cs`) maps to its home region. Unknown tags get English. */
export function localeConventions(locale: string | undefined): LocaleConventions {
  const tag = locale ?? DEFAULT_LOCALE;
  const exact = LOCALE_CONVENTIONS[tag];
  if (exact) return exact;
  const region = LANGUAGE_DEFAULT_REGION[tag.slice(0, 2).toLowerCase()];
  return (region && LOCALE_CONVENTIONS[region]) || { language: "English", dateFormat: "yyyy-mm-dd" };
}

// The typed contract between a model and the Office compilers.

export * from "./common";
export { isDateFormat, isoDateSerial, looksLikeDateText } from "./dates";
export * from "./refs";
export * from "./workbook";
export * from "./deck";
export * from "./document";
export { FONT_FAMILY, luminance, PALETTE, placeholderColorOn, SPACING_SCALE, TYPE_SCALE } from "./design";
export { currencyIn, formatMoney, isSummableColumn, moneyColumns, PER_UNIT_HEADER, perUnitColumns, totalsRow, totalWord, type PlainCell, unitPriceTotal } from "./totals";
export { countPlaceholders, hasPlaceholder, PLACEHOLDER_PATTERN, showPlaceholders, splitPlaceholders, type TextPart } from "./placeholder";
export { checkWorkbookSpec } from "./check-workbook";
export { addTitleRow, attachHeaderRows, inputsFirst, layoutWorkbookSpec, mergeInputSheets, monthHeadersWithYear, remapFormula, remapSheet, SHEET_TITLE_STYLE } from "./layout-workbook";
export { checkDeckSpec, DECK_FIT_LIMITS, statFigureLength } from "./check-deck";
export { checkDocumentSpec, DOCUMENT_LIMITS } from "./check-document";
export {
  normalizeDeckSpec,
  normalizeDocumentSpec,
  normalizeWorkbookSpec,
  parseDeckSpec,
  parseDocumentSpec,
  parseWorkbookSpec,
  type SpecResult,
} from "./parse";
export { EXAMPLE_DECK_SPEC, EXAMPLE_DOCUMENT_SPEC, EXAMPLE_WORKBOOK_SPEC } from "./examples";
export {
  CONVENTION_LOCALES,
  DEFAULT_LOCALE,
  DESIGN_RULES,
  localeConventions,
  localeTag,
  reviewChecklist,
  rulesFor,
  type DesignRule,
  type LocaleConventions,
  type OfficeFormat,
  type RuleCheck,
} from "./rules";
export { checkStyle, type StyleIssue, type StyleTarget, type StyleText } from "./style";
export {
  FILLER_PHRASES,
  isHeadlineCase,
  LONG_ITEM_WORDS,
  proseStats,
  type ProseOptions,
  type ProseStats,
} from "./prose";
export { NUMBER_FORMAT_PRESETS, numberFormatPreset } from "./number-presets";

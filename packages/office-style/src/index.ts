// Copy the style of an Office file: profile, rules, checks.

export { extractStyle, styleKind, type ExtractOptions, type StyleKind } from "./extract";
export { describeStyle, type DescribeOptions } from "./describe";
export { checkWritingStyle, textPieces, type CheckWritingOptions, type WritingFinding, type WritingText } from "./check";
export { analyzeWriting, splitSentences, type WritingSample } from "./writing";
export { detectLanguage } from "./language";
export { styleRole as wordStyleRole, wordStyles, type WordStyle } from "./docx";
export { masterBackground, placeholders, readMaster, type PptxLayout, type PptxMaster, type PptxPlaceholder } from "./pptx";
export { fillColor, fontOf, readXlsxStyles, type XlsxStyles } from "./xlsx";
export { drawingColor, readClrMap, readTheme, themeColor } from "./theme";
export {
  DeckLookSchema,
  DocumentLookSchema,
  STYLE_PROFILE_VERSION,
  StyleProfileSchema,
  ThemeSchema,
  WorkbookLookSchema,
  WritingProfileSchema,
  type DeckLook,
  type DocumentLook,
  type StyleProfile,
  type TextStyle,
  type Theme,
  type ThemeColors,
  type WorkbookLook,
  type WritingProfile,
} from "./profile";

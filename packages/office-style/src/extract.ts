import { DEFAULT_ZIP_LIMITS, isZip, OfficeReadError, openZip, type ZipLimits } from "@vatsonai/office-read";
import { extractDocx } from "./docx";
import { extractPptx } from "./pptx";
import { STYLE_PROFILE_VERSION, type StyleProfile, StyleProfileSchema } from "./profile";
import { readTheme } from "./theme";
import { analyzeWriting } from "./writing";
import { extractXlsx } from "./xlsx";

// extractStyle: Office file bytes in, StyleProfile out. The zip is opened with
// the same hard limits as office-read, so a crafted file cannot exhaust memory.
// No network, no model call, no clock: the same bytes give the same profile.

export interface ExtractOptions {
  limits?: Partial<ZipLimits>;
}

const MAIN = { docx: "word/document.xml", pptx: "ppt/presentation.xml", xlsx: "xl/workbook.xml" } as const;
const THEME = { docx: "word/theme/theme1.xml", pptx: "ppt/theme/theme1.xml", xlsx: "xl/theme/theme1.xml" } as const;

export type StyleKind = keyof typeof MAIN;

/** The Office kind of the bytes, or null when they are not a .docx, .pptx or .xlsx. */
export function styleKind(bytes: Uint8Array, limits?: Partial<ZipLimits>): StyleKind | null {
  if (!isZip(bytes)) return null;
  const zip = openZip(bytes, { ...DEFAULT_ZIP_LIMITS, ...limits });
  return (Object.keys(MAIN) as StyleKind[]).find((k) => zip.has(MAIN[k])) ?? null;
}

/** The StyleProfile of a .docx, .pptx or .xlsx file. Throws `OfficeReadError` for anything else. */
export function extractStyle(bytes: Uint8Array, opts: ExtractOptions = {}): StyleProfile {
  if (!isZip(bytes)) throw new OfficeReadError("unsupported", "Not a .docx, .pptx or .xlsx file");
  const zip = openZip(bytes, { ...DEFAULT_ZIP_LIMITS, ...opts.limits });
  const kind = (Object.keys(MAIN) as StyleKind[]).find((k) => zip.has(MAIN[k]));
  if (!kind) throw new OfficeReadError("unsupported", "Zip file is not a .docx, .pptx or .xlsx");
  const themePart = kind === "pptx" ? (zip.names.filter((n) => /^ppt\/theme\/theme\d+\.xml$/.test(n)).sort()[0] ?? THEME.pptx) : THEME[kind];
  const theme = readTheme(zip.text(themePart));

  let profile: StyleProfile;
  if (kind === "docx") {
    const { look, sample } = extractDocx(zip, theme);
    profile = { version: STYLE_PROFILE_VERSION, kind, theme, document: look, writing: analyzeWriting(sample) };
  } else if (kind === "pptx") {
    const { look, sample } = extractPptx(zip, theme);
    profile = { version: STYLE_PROFILE_VERSION, kind, theme, deck: look, writing: analyzeWriting(sample) };
  } else {
    const { look, sample } = extractXlsx(zip, theme);
    profile = { version: STYLE_PROFILE_VERSION, kind, theme, workbook: look, writing: analyzeWriting(sample) };
  }
  // The schema is the contract: a field this code fills wrongly fails here, not in a caller.
  return StyleProfileSchema.parse(profile);
}

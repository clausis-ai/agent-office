import { csvText, looksLikeText } from "./csv";
import { docxText } from "./docx";
import { pptxText } from "./pptx";
import type { HiddenFlags, PartText, ReadKind } from "./types";
import { xlsxText } from "./xlsx";
import { DEFAULT_ZIP_LIMITS, isZip, OfficeReadError, openZip, type ZipArchive, type ZipLimits } from "./zip";

export interface ReadOptions {
  /** A hint, such as the file extension. The bytes decide when they clearly say otherwise. */
  kind?: ReadKind;
  /** Longest text returned. Default 100 000 characters. */
  maxChars?: number;
  /**
   * Include hidden sheets, rows, columns, slides, hidden text and comments in
   * the text, each marked as hidden. Default true. When false they are left
   * out; the flags still say they exist.
   */
  includeHidden?: boolean;
  /**
   * Word tracked changes: "marked" (default) shows inserted text as {+...+}
   * and deleted text as [-...-]; "accepted" reads the text as if every change
   * were accepted.
   */
  changes?: "marked" | "accepted";
  /**
   * Workbooks: each value with its cell reference, and each formula next to
   * its result (`B6: =SUM(B2:B5) -> 1,200`); rows that add up the rows above
   * end with "(total row)". Use it before planning an edit. Default false.
   */
  cells?: boolean;
  /** Zip size limits; see `DEFAULT_ZIP_LIMITS`. */
  limits?: Partial<ZipLimits>;
}

export interface ReadResult {
  kind: ReadKind;
  text: string;
  /** True when the text was cut at `maxChars` or at the row limit. */
  truncated: boolean;
  /** True when the file has any hidden content (see `hiddenFlags`). */
  hidden: boolean;
  hiddenFlags: HiddenFlags;
}

export const DEFAULT_MAX_CHARS = 100_000;
const CUT_MARK = "\n[truncated: the file has more text]";

const MAIN_PART: Record<Exclude<ReadKind, "csv">, string> = {
  docx: "word/document.xml",
  xlsx: "xl/workbook.xml",
  pptx: "ppt/presentation.xml",
};

function zipKind(zip: ZipArchive): Exclude<ReadKind, "csv"> | null {
  for (const [kind, part] of Object.entries(MAIN_PART) as [Exclude<ReadKind, "csv">, string][]) {
    if (zip.has(part)) return kind;
  }
  return null;
}

/** The kind of a file from its bytes: zip contents for Office files, a text check for CSV; null when neither. */
export function detectKind(bytes: Uint8Array, limits?: Partial<ZipLimits>): ReadKind | null {
  if (isZip(bytes)) return zipKind(openZip(bytes, { ...DEFAULT_ZIP_LIMITS, ...limits }));
  return looksLikeText(bytes) ? "csv" : null;
}

/** Plain text of a .docx, .xlsx, .pptx or .csv file. Throws `OfficeReadError` on files it cannot read. */
export async function readText(bytes: Uint8Array, opts: ReadOptions = {}): Promise<ReadResult> {
  const includeHidden = opts.includeHidden ?? true;
  const maxChars = opts.maxChars ?? DEFAULT_MAX_CHARS;
  const limits = { ...DEFAULT_ZIP_LIMITS, ...opts.limits };
  if (bytes.length > limits.maxBytes) throw new OfficeReadError("too_large", `File is ${bytes.length} bytes; the limit is ${limits.maxBytes}`);

  let kind: ReadKind;
  let part: PartText;
  if (isZip(bytes)) {
    const zip = openZip(bytes, limits);
    const found = zipKind(zip);
    if (!found) throw new OfficeReadError("unsupported", "Zip file is not a .docx, .xlsx or .pptx");
    kind = found;
    part = kind === "docx" ? docxText(zip, { includeHidden, changes: opts.changes ?? "marked" })
          : kind === "xlsx"
            ? xlsxText(zip, { includeHidden, cells: opts.cells ?? false })
            : pptxText(zip, { includeHidden });
  } else if (bytes[0] === 0xd0 && bytes[1] === 0xcf && bytes[2] === 0x11 && bytes[3] === 0xe0) {
    throw new OfficeReadError("unsupported", "Legacy binary (.doc, .xls, .ppt) or encrypted Office files are not supported");
  } else if (looksLikeText(bytes)) {
    kind = "csv";
    part = csvText(bytes);
  } else {
    throw new OfficeReadError("unsupported", `Not a ${opts.kind ? `.${opts.kind}` : "readable"} file`);
  }

  let { text, truncated } = part;
  if (text.length > maxChars) {
    text = text.slice(0, Math.max(0, maxChars - CUT_MARK.length)).trimEnd();
    truncated = true;
  }
  if (truncated) text += CUT_MARK;

  const hiddenFlags: HiddenFlags = { sheets: false, rows: false, columns: false, slides: false, text: false, comments: false, ...part.flags };
  return { kind, text, truncated, hidden: Object.values(hiddenFlags).some(Boolean), hiddenFlags };
}

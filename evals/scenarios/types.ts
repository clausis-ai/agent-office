// Scenario library types. A scenario is one realistic request a business user
// would type, the file type it should produce, and deterministic expectations
// that can be checked on the produced file's bytes with no model and no human.

export type FileType = "xlsx" | "docx" | "pptx" | "csv";

/**
 * - full-data: the brief gives every figure, name and date the file may hold;
 * - no-data: the brief names the content but gives no figures, names or dates;
 *   every missing fact must be a visible `[[placeholder]]`;
 * - input-file: a file is attached and the result is a new file built from it;
 * - edit: a file is attached and the result is that file, changed.
 */
export type Variant = "full-data" | "no-data" | "input-file" | "edit";

export type Lang = "en" | "hu";

/** A computed result some cell (or text figure) must show, within `tolerance`. */
export interface ResultExpectation {
  label: string;
  /** Any of these values passes (sign or percent-vs-share variants). */
  values: number[];
  tolerance: number;
}

export interface Expectations {
  /**
   * Each entry must appear in the file's visible text. `a|b` means a or b.
   * Matching ignores case, and thousands separators between digits
   * ("1,250,000", "1 250 000" and "1250000" all match "1250000").
   */
  contains?: string[];
  /** None of these may appear (an old value an edit must replace). */
  absent?: string[];
  /** Documents: headings (or decks: slide titles) that must exist, matched like `contains` on heading text only. */
  headings?: string[];
  minSlides?: number;
  maxSlides?: number;
  /** Documents: rendered page count bounds (LibreOffice). */
  minPages?: number;
  maxPages?: number;
  /** Least number of native chart parts. */
  charts?: number;
  /** Workbooks: least number of formula cells. */
  formulas?: number;
  /** Workbooks: functions some formula must use, e.g. "SUM", "PMT". `a|b` means a or b. */
  functions?: string[];
  /** Workbooks: a row labelled total whose cells hold a SUM or SUBTOTAL formula. */
  totalsRow?: boolean;
  /** Workbooks: least number of sheets. */
  sheets?: number;
  /** Workbooks: computed results that must appear among the cell values. */
  results?: ResultExpectation[];
  /** Documents and decks: least number of tables. */
  tables?: number;
  /** CSV: the header row, exactly (after trimming a BOM). */
  csvHeaders?: string[];
  /** CSV: exact number of data rows (not counting the header). */
  csvRows?: number;
  /** Least number of distinct `[[placeholder]]` marks. */
  minPlaceholders?: number;
  /** Most `[[placeholder]]` marks (a filled template must have none left). */
  maxPlaceholders?: number;
  /**
   * Every figure in the file (3+ digits, not a year) must come from the brief,
   * the input file or `allowNumbers`. Workbook cell values computed by a
   * formula are exempt; their literal inputs are not.
   */
  noInventedNumbers?: boolean;
  /** Figures a correct file may show that the brief does not spell out (derived totals, growth rates). */
  allowNumbers?: string[];
  /** Documents: a table-of-contents field. */
  toc?: boolean;
  /** Documents: least number of footnotes. */
  footnotes?: number;
  /** Documents: tracked insertions or deletions (w:ins / w:del). */
  trackedChanges?: boolean;
  /** Edits: the produced file is the input file changed, not rebuilt (most of its package parts are byte-identical). */
  keepsInput?: boolean;
}

export interface Scenario {
  id: string;
  type: FileType;
  /** What kind of business document, e.g. "cash flow", "board update". */
  category: string;
  variant: Variant;
  lang: Lang;
  /** The request, as a business user would type it. */
  brief: string;
  /** Input file attached to the brief: a key of INPUTS in inputs.ts. */
  input?: string;
  expect: Expectations;
  /** True for the 13 briefs of the earlier benchmark (ids preserved). */
  legacy?: boolean;
}

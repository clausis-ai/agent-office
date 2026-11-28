export type ReadKind = "docx" | "xlsx" | "pptx" | "csv";

/**
 * Content a reader of the file would not see at first glance. Each flag is
 * true when the file has that kind of content, whether or not it was included
 * in the text.
 */
export interface HiddenFlags {
  /** Hidden or very hidden worksheets. */
  sheets: boolean;
  /** Hidden worksheet rows. */
  rows: boolean;
  /** Hidden worksheet columns. */
  columns: boolean;
  /** Slides set not to show in the slide show. */
  slides: boolean;
  /** Word text formatted as hidden. */
  text: boolean;
  /** Comments on cells, slides or document text. */
  comments: boolean;
}

/** What one format reader returns before the shared cut and flags. */
export interface PartText {
  text: string;
  truncated: boolean;
  flags: Partial<HiddenFlags>;
}

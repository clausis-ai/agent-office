// Rows to CSV bytes. RFC 4180 quoting, a UTF-8 byte order mark and CRLF line
// ends by default so Excel opens the file with the right encoding. Text cells
// that a spreadsheet would run as a formula get a leading apostrophe; text
// that is a plain number ("-1200.50") or an international phone number
// ("+44 20 7946 0101") is written as given.
//
// A number cell is a JavaScript number, so it has no trailing zeros: 1200.50
// arrives as 1200.5. Pass an amount whose decimals must stay as written as a
// string, or set `decimals` for its column.

export type CsvCell = string | number | boolean | Date | null | undefined;

export interface CsvOptions {
  /** Field separator. Default `,`; `;` suits locales with a decimal comma. */
  delimiter?: "," | ";" | "\t";
  /** Header row written before the rows. */
  header?: readonly string[];
  /** Start with a UTF-8 byte order mark. Default: only when the text has non-ASCII characters (Excel needs it to read those). */
  bom?: boolean;
  /** Default `\r\n` (RFC 4180). */
  lineEnding?: "\r\n" | "\n";
  /**
   * BCP 47 tag. When set, numbers use the locale's decimal separator (no
   * grouping) and dates the locale's short date. Default: `1234.5` and ISO dates.
   */
  locale?: string;
  /**
   * Prefix text cells that start with `=`, `+`, `-`, `@`, tab or carriage
   * return with `'`, so a spreadsheet shows them as text instead of running
   * them. Default true. Number cells, text that is a plain decimal number
   * such as `"-1200.50"` or `"+3"` (a spreadsheet reads it as that number,
   * nothing runs), and international phone numbers such as
   * `"+44 20 7946 0101"` (digits and separators only, nothing can run) are
   * never changed.
   */
  guardFormulas?: boolean;
  /**
   * Decimals of number cells. An array gives a fixed count per column (by
   * index; `null` leaves that column as is): `[null, 2]` writes 1200.5 as
   * `1200.50`. `"column"` writes every number of a column with the most
   * decimals any number in that column has, so 1200.5 next to 99.95 becomes
   * `1200.50`. Default: each number as short as it is. Text cells are never
   * reformatted.
   */
  decimals?: "column" | readonly (number | null | undefined)[];
}

const FORMULA_START = /^[=+\-@\t\r]/;
/** Text that is a plain decimal number: a spreadsheet reads it as that number, so it needs no guard. */
const PLAIN_NUMBER = /^[+-]?(\d+(\.\d*)?|\.\d+)$/;
/**
 * An international phone number: `+`, a digit, then only digits, spaces,
 * brackets, dots, slashes and hyphens, ending in a digit ("+44 20 7946 0101",
 * "+1 (555) 010-0199"). It has no letters (so no function name, cell
 * reference or DDE command), no `=`, `@`, `|`, `+`, `*` or `,` after the
 * start, so a spreadsheet that reads it as a formula can at most compute
 * arithmetic on its digits; nothing runs. It is written as given, because the
 * apostrophe would land in the person's CRM or address book. Trade-off: a
 * spreadsheet that opens the CSV directly may compute such a cell, or show an
 * error, instead of the text; an import into another system gets the number
 * as written.
 */
const PHONE_NUMBER = /^\+\d[\d ().\/-]*\d$/;
/** Most decimals `decimals: "column"` gives a column. */
const MAX_DECIMALS = 10;

/** Decimals a finite number shows in its shortest form (0 for exponent forms). */
function decimalsOf(n: number): number {
  const s = String(n);
  if (/e/i.test(s)) return 0;
  const dot = s.indexOf(".");
  return dot === -1 ? 0 : Math.min(MAX_DECIMALS, s.length - dot - 1);
}

/** Fixed decimals per column index, from the `decimals` option. */
function columnDecimals(rows: readonly (readonly CsvCell[])[], decimals: CsvOptions["decimals"]): (number | undefined)[] {
  if (!decimals) return [];
  if (decimals !== "column") return decimals.map((d) => (d === null || d === undefined ? undefined : Math.max(0, Math.min(20, Math.trunc(d)))));
  const out: (number | undefined)[] = [];
  for (const row of rows) {
    row.forEach((cell, i) => {
      if (typeof cell === "number" && Number.isFinite(cell)) out[i] = Math.max(out[i] ?? 0, decimalsOf(cell));
    });
  }
  return out;
}
const BOM = "﻿";

/** CSV text without the byte order mark. */
export function csvText(rows: readonly (readonly CsvCell[])[], opts: CsvOptions = {}): string {
  const delimiter = opts.delimiter ?? ",";
  const eol = opts.lineEnding ?? "\r\n";
  const guard = opts.guardFormulas ?? true;
  const number = opts.locale ? new Intl.NumberFormat(opts.locale, { useGrouping: false, maximumFractionDigits: 20 }) : null;
  const fixed = new Map<number, Intl.NumberFormat>();
  const numberAt = (n: number, places: number | undefined): string => {
    if (places === undefined) return number ? number.format(n) : String(n);
    if (!opts.locale) return n.toFixed(places);
    let f = fixed.get(places);
    if (!f) fixed.set(places, (f = new Intl.NumberFormat(opts.locale, { useGrouping: false, minimumFractionDigits: places, maximumFractionDigits: places })));
    return f.format(n);
  };
  const places = columnDecimals(rows, opts.decimals);
  const date = opts.locale ? new Intl.DateTimeFormat(opts.locale, { dateStyle: "short", timeZone: "UTC" }) : null;
  const needsQuotes = (s: string) => s.includes(delimiter) || /["\r\n]/.test(s) || s !== s.trim();

  const field = (cell: CsvCell, col: number): string => {
    let s: string;
    if (cell === null || cell === undefined) return "";
    if (typeof cell === "number") s = Number.isFinite(cell) ? numberAt(cell, places[col]) : "";
    else if (typeof cell === "boolean") s = cell ? "TRUE" : "FALSE";
    else if (cell instanceof Date) s = date ? date.format(cell) : isoDate(cell);
    else s = guard && FORMULA_START.test(cell) && !PLAIN_NUMBER.test(cell) && !PHONE_NUMBER.test(cell) ? `'${cell}` : cell;
    return needsQuotes(s) ? `"${s.replace(/"/g, '""')}"` : s;
  };

  const header = opts.header ? [opts.header.map((h) => field(h, -1)).join(delimiter)] : [];
  const lines = [...header, ...rows.map((row) => row.map(field).join(delimiter))];
  return lines.length ? lines.join(eol) + eol : "";
}

/**
 * CSV file bytes (UTF-8). The byte order mark is written only when the text needs it (any
 * non-ASCII character, which Excel would misread without it) unless `bom` says otherwise:
 * a plain-ASCII export stays byte-clean for the systems that import it.
 */
export function writeCsv(rows: readonly (readonly CsvCell[])[], opts: CsvOptions = {}): Uint8Array {
  const text = csvText(rows, opts);
  return new TextEncoder().encode((opts.bom ?? /[^\x00-\x7F]/.test(text) ? BOM : "") + text);
}

/** `YYYY-MM-DD` for a date at UTC midnight, else the full ISO timestamp. */
function isoDate(d: Date): string {
  if (Number.isNaN(d.getTime())) return "";
  const iso = d.toISOString();
  return iso.endsWith("T00:00:00.000Z") ? iso.slice(0, 10) : iso;
}

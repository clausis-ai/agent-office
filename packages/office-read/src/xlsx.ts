import type { HiddenFlags, PartText } from "./types";
import { attr, decodeXml, relationships, relsPathOf } from "./xml";
import type { ZipArchive } from "./zip";

// Workbook text: per sheet in workbook order, one line per row with cells
// joined by " | ". Formulas give their cached value; dates, times and
// percentages print as the cell shows them, not as the stored number. Hidden
// sheets, rows and columns are read too, and marked.

/** Rows read from all sheets together; past this the text is cut. */
export const XLSX_MAX_ROWS = 20_000;

/** Text runs of a shared string or inline string. */
function runs(xml: string): string {
  let out = "";
  for (const m of xml.matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g)) out += decodeXml(m[1] ?? "");
  return out;
}

/** "B12" -> 1 (zero-based column). */
function columnOf(ref: string): number {
  const letters = /^[A-Z]+/i.exec(ref)?.[0]?.toUpperCase() ?? "";
  let col = 0;
  for (const letter of letters) col = col * 26 + (letter.charCodeAt(0) - 64);
  return Math.max(0, col - 1);
}

const BUILTIN_DATE_FORMATS = new Set([14, 15, 16, 17, 22]);
const BUILTIN_TIME_FORMATS = new Set([18, 19, 20, 21, 45, 46, 47]);
const BUILTIN_NUMBER_FORMATS = new Map<number, string>([
  [1, "0"],
  [2, "0.00"],
  [3, "#,##0"],
  [4, "#,##0.00"],
  [37, "#,##0 ;(#,##0)"],
  [38, "#,##0 ;(#,##0)"],
  [39, "#,##0.00;(#,##0.00)"],
  [40, "#,##0.00;(#,##0.00)"],
]);
const BUILTIN_PERCENT_DECIMALS = new Map([
  [9, 0],
  [10, 2],
]);

type SerialKind = "date" | "time";
type CellKind = SerialKind | { percent: number } | { code: string };

/**
 * What a format code shows: a date when it has d or y, a time when only h or
 * s, a percent when it has `%`. Quoted text, escapes and [..] sections do not
 * count; an elapsed duration (`[h]:mm`) stays a number.
 */
function formatKind(code: string): CellKind | null {
  const first = code.split(";")[0]!.replace(/"[^"]*"/g, "").replace(/[\\_*]./g, "");
  if (/\[[hms]+\]/i.test(first)) return null;
  const bare = first.replace(/\[[^\]]*\]/g, "").toLowerCase();
  if (/[dy]/.test(bare)) return "date";
  if (/[hs]/.test(bare)) return "time";
  if (bare.includes("%")) return { percent: /\.([0#?]*)/.exec(bare)?.[1]?.length ?? 0 };
  if (/^general$/i.test(bare.trim()) || !/[0#?]/.test(bare)) return null;
  return { code };
}

/** Per cell style index, whether the cell shows a date, a time or a percent. */
function styleKinds(styles: string): Array<CellKind | null> {
  const custom = new Map<number, string>();
  for (const fmt of styles.matchAll(/<numFmt\b[^>]*>/g)) {
    const id = Number(attr(fmt[0], "numFmtId"));
    const code = attr(fmt[0], "formatCode");
    if (Number.isFinite(id) && code !== undefined) custom.set(id, code);
  }
  const xfs = /<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(styles)?.[1] ?? "";
  return [...xfs.matchAll(/<xf\b[^>]*>/g)].map((xf) => {
    const id = Number(attr(xf[0], "numFmtId") ?? 0);
    const code = custom.get(id);
    if (code !== undefined) return formatKind(code);
    if (BUILTIN_DATE_FORMATS.has(id)) return "date";
    if (BUILTIN_TIME_FORMATS.has(id)) return "time";
    const decimals = BUILTIN_PERCENT_DECIMALS.get(id);
    if (decimals !== undefined) return { percent: decimals };
    const builtin = BUILTIN_NUMBER_FORMATS.get(id);
    return builtin ? { code: builtin } : null;
  });
}

const DAY_MS = 86_400_000;
// Day 0 of the 1900 date system is 1899-12-30 (Excel keeps a 29 February 1900
// that never was, so serials from 61 on match this base); the 1904 system
// starts on 1904-01-01.
const BASE_1900 = Date.UTC(1899, 11, 30);
const BASE_1904 = Date.UTC(1904, 0, 1);
const two = (n: number) => String(n).padStart(2, "0");

/** A stored serial as `YYYY-MM-DD` (plus ` HH:MM` when it has a time), or `HH:MM` for a time; null when it is no plausible date. */
export function excelSerialText(raw: string, kind: SerialKind, date1904 = false): string | null {
  const serial = Number(raw);
  if (!Number.isFinite(serial) || serial < 0 || serial >= 2_958_466) return null;
  const days = !date1904 && serial < 60 ? serial + 1 : serial;
  const base = date1904 ? BASE_1904 : BASE_1900;
  const at = new Date(base + Math.round(days * 86_400) * 1000);
  const clock = `${two(at.getUTCHours())}:${two(at.getUTCMinutes())}${at.getUTCSeconds() ? `:${two(at.getUTCSeconds())}` : ""}`;
  if (kind === "time") return clock;
  const day = `${at.getUTCFullYear()}-${two(at.getUTCMonth() + 1)}-${two(at.getUTCDate())}`;
  return (at.getTime() - base) % DAY_MS === 0 ? day : `${day} ${clock}`;
}

/** A stored fraction under a percent format: `0.27` -> `27%`. */
export function percentText(raw: string, decimals: number): string | null {
  const value = Number(raw);
  if (!Number.isFinite(value)) return null;
  const text = (value * 100).toFixed(Math.min(decimals, 20));
  return `${/^-0(\.0+)?$/.test(text) ? text.slice(1) : text}%`;
}

/**
 * A stored number as a number format shows it, for the common codes:
 * grouping, decimals, currency text, negative and zero sections, scaling by
 * trailing commas. Null when the code is one it does not know (scientific,
 * fractions); the caller then prints the number itself.
 */
export function formattedNumberText(raw: string, code: string): string | null {
  const value = Number(raw);
  if (!Number.isFinite(value)) return null;
  const sections = splitSections(code);
  let section = sections[0]!;
  let n = value;
  let sign = "";
  if (value < 0 && sections.length > 1) {
    section = sections[1]!;
    n = -value;
  } else if (value < 0) {
    n = -value;
    sign = "-";
  }
  if (value === 0 && sections.length > 2) section = sections[2]!;
  // Literal text, colours, conditions, padding and fill characters.
  const pieces: Array<{ lit: string } | { num: string }> = [];
  let i = 0;
  let lit = "";
  let num = "";
  const pushLit = () => {
    if (lit) pieces.push({ lit });
    lit = "";
  };
  const pushNum = () => {
    if (num) pieces.push({ num });
    num = "";
  };
  while (i < section.length) {
    const ch = section[i]!;
    if (ch === '"') {
      pushNum();
      const end = section.indexOf('"', i + 1);
      lit += section.slice(i + 1, end < 0 ? undefined : end);
      i = end < 0 ? section.length : end + 1;
    } else if (ch === "\\") {
      pushNum();
      lit += section[i + 1] ?? "";
      i += 2;
    } else if (ch === "_") {
      pushNum();
      lit += " ";
      i += 2;
    } else if (ch === "*") {
      // A fill character: one space stands for a space fill, other fills drop.
      pushNum();
      if (section[i + 1] === " ") lit += " ";
      i += 2;
    } else if (ch === "[") {
      pushNum();
      const end = section.indexOf("]", i);
      const inner = section.slice(i + 1, end < 0 ? undefined : end);
      // [$EUR-x] or [$€-x]: the currency text before the dash.
      if (inner.startsWith("$")) lit += inner.slice(1).split("-")[0];
      i = end < 0 ? section.length : end + 1;
    } else if ("0#?".includes(ch) || (num && ",.".includes(ch)) || (ch === "." && /[0#?]/.test(section[i + 1] ?? ""))) {
      pushLit();
      num += ch;
      i++;
    } else if (/[eE]/.test(ch) && num) {
      return null;
    } else if (ch === "/" && num) {
      return null;
    } else if (ch === "@") {
      pushNum();
      lit += raw;
      i++;
    } else {
      pushNum();
      lit += ch;
      i++;
    }
  }
  pushNum();
  pushLit();
  const numbers = pieces.filter((p): p is { num: string } => "num" in p);
  if (numbers.length !== 1) return numbers.length ? null : `${sign}${pieces.map((p) => ("lit" in p ? p.lit : "")).join("")}`.trim();
  let pattern = numbers[0]!.num;
  let scaled = n;
  while (pattern.endsWith(",")) {
    pattern = pattern.slice(0, -1);
    scaled /= 1000;
  }
  const [whole = "", frac = ""] = pattern.split(".");
  const required = (frac.match(/0/g) ?? []).length;
  const decimals = (frac.match(/[0#?]/g) ?? []).length;
  const group = whole.includes(",");
  let text = scaled.toFixed(Math.min(decimals, 20));
  if (decimals > required) {
    // Optional digits (# or ?) drop trailing zeros down to the required ones.
    const [w = "", f = ""] = text.split(".");
    const kept = f.replace(/0+$/, "").padEnd(required, "0");
    text = kept ? `${w}.${kept}` : w;
  }
  if (group) {
    const [w = "", f] = text.split(".");
    text = `${w.replace(/\B(?=(\d{3})+(?!\d))/g, ",")}${f !== undefined ? `.${f}` : ""}`;
  }
  if (/^0+(\.0+)?$/.test(text)) sign = "";
  const out = pieces.map((p) => ("lit" in p ? p.lit : text)).join("");
  return `${sign}${out}`.replace(/\s+/g, " ").trim();
}

function splitSections(code: string): string[] {
  const out: string[] = [];
  let cur = "";
  let quoted = false;
  for (let i = 0; i < code.length; i++) {
    const ch = code[i]!;
    if (ch === '"') quoted = !quoted;
    if (ch === "\\" && !quoted) {
      cur += ch + (code[i + 1] ?? "");
      i++;
      continue;
    }
    if (ch === ";" && !quoted) {
      out.push(cur);
      cur = "";
    } else cur += ch;
  }
  out.push(cur);
  return out;
}

/** A stored number without binary float noise past 15 significant digits: `0.30000000000000004` -> `0.3`. */
export function numberText(raw: string): string {
  const decimal = /^-?(\d+)\.(\d+)$/.exec(raw);
  if (!decimal) return raw;
  if (`${decimal[1]}${decimal[2]}`.replace(/^0+/, "").length <= 15) return raw;
  const shown = String(Number(Number(raw).toPrecision(15)));
  return /e/i.test(shown) ? raw : shown;
}

/** Hidden column indexes (zero-based) from a sheet's `<cols>`. */
function hiddenColumns(xml: string): Set<number> {
  const out = new Set<number>();
  const cols = /<cols>([\s\S]*?)<\/cols>/.exec(xml)?.[1] ?? "";
  for (const m of cols.matchAll(/<col\b[^>]*>/g)) {
    const hidden = attr(m[0], "hidden");
    if (hidden !== "1" && hidden !== "true") continue;
    const min = Number(attr(m[0], "min"));
    const max = Math.min(Number(attr(m[0], "max")), min + 16_384);
    for (let c = min; c <= max; c++) out.add(c - 1);
  }
  return out;
}

export interface XlsxReadOptions {
  includeHidden: boolean;
  /** Each value with its cell reference, and each formula next to its result: `B6: =SUM(B2:B5) -> 1,200`. */
  cells?: boolean;
}

export function xlsxText(zip: ZipArchive, opts: XlsxReadOptions): PartText {
  const flags: Partial<HiddenFlags> = {};
  const shared: string[] = [];
  const sharedXml = zip.text("xl/sharedStrings.xml");
  if (sharedXml) for (const si of sharedXml.matchAll(/<si>([\s\S]*?)<\/si>/g)) shared.push(runs(si[1] ?? ""));

  const workbook = zip.text("xl/workbook.xml") ?? "";
  const date1904 = /<workbookPr\b[^>]*\bdate1904="(?:1|true)"/.test(workbook);
  const kinds = styleKinds(zip.text("xl/styles.xml") ?? "");
  const rels = relationships(zip.text("xl/_rels/workbook.xml.rels"), "xl/workbook.xml");

  const sections: string[] = [];
  let rowsLeft = XLSX_MAX_ROWS;
  let truncated = false;
  for (const sheet of workbook.matchAll(/<sheet\b[^>]*>/g)) {
    const name = attr(sheet[0], "name") || "Sheet";
    const state = attr(sheet[0], "state");
    const hiddenSheet = state === "hidden" || state === "veryHidden";
    const path = rels.get(attr(sheet[0], "r:id") ?? "")?.target;
    const xml = path ? zip.text(path) : null;
    if (!path || !xml) continue;
    if (hiddenSheet) flags.sheets = true;
    if (hasComments(zip, path)) flags.comments = true;
    if (hiddenSheet && !opts.includeHidden) continue;

    const sharedFormulas = new Map<string, { formula: string; ref: string }>();
    const hiddenCols = hiddenColumns(xml);
    if (hiddenCols.size) flags.columns = true;
    const lines: string[] = [];
    for (const row of xml.matchAll(/<row\b([^>]*)>([\s\S]*?)<\/row>/g)) {
      if (rowsLeft === 0) {
        truncated = true;
        break;
      }
      const hiddenRow = /\bhidden="(?:1|true)"/.test(row[1] ?? "");
      if (hiddenRow) flags.rows = true;
      if (hiddenRow && !opts.includeHidden) continue;
      const cells: string[] = [];
      const formulas: string[] = [];
      const rowNumber = Number(/\br="(\d+)"/.exec(row[1] ?? "")?.[1] ?? lines.length + 1);
      for (const cell of (row[2] ?? "").matchAll(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
        const attrs = cell[1] ?? "";
        const inner = cell[2] ?? "";
        const type = /\bt="([^"]+)"/.exec(attrs)?.[1];
        const ref = /\br="([^"]+)"/.exec(attrs)?.[1];
        const raw = /<v>([\s\S]*?)<\/v>/.exec(inner)?.[1];
        let value = "";
        if (type === "s" && raw !== undefined) value = shared[Number(raw)] ?? "";
        else if (type === "inlineStr") value = runs(inner);
        else if (type === "b" && raw !== undefined) value = raw === "1" ? "TRUE" : "FALSE";
        else if (raw !== undefined) {
          const numeric = type === undefined || type === "n";
          const kind = numeric ? kinds[Number(/\bs="(\d+)"/.exec(attrs)?.[1] ?? 0)] : null;
          const shown = !kind
            ? null
            : typeof kind === "object"
              ? "percent" in kind
                ? percentText(raw, kind.percent)
                : formattedNumberText(raw, kind.code)
              : excelSerialText(raw, kind, date1904);
          value = shown || (numeric ? numberText(decodeXml(raw)) : decodeXml(raw));
        }
        value = value.replace(/\s+/g, " ").trim();
        const formula = opts.cells ? formulaOf(inner, ref, sharedFormulas) : undefined;
        if (!value && !formula) continue;
        const col = ref ? columnOf(ref) : cells.length;
        if (opts.cells) {
          const at = ref ?? `${columnName(col)}${rowNumber}`;
          if (formula) {
            formulas.push(formula);
            value = `${at}: =${formula} -> ${value || "(no result yet)"}`;
          } else value = `${at}: ${value}`;
        }
        if (hiddenCols.has(col)) {
          if (!opts.includeHidden) continue;
          value = `(hidden column) ${value}`;
        }
        while (cells.length < col) cells.push("");
        cells[col] = value;
      }
      if (cells.some(Boolean)) {
        const shown = opts.cells ? cells.filter(Boolean) : cells;
        const total = opts.cells ? totalRowNote(formulas, rowNumber) : "";
        lines.push(`${hiddenRow ? "(hidden row) " : ""}${shown.join(" | ")}${total}`);
        rowsLeft -= 1;
      }
    }

    const notes = opts.includeHidden ? sheetComments(zip, path) : [];
    if (lines.length || notes.length) {
      const head = `[Sheet: ${name}${hiddenSheet ? " (hidden)" : ""}]`;
      sections.push([head, ...lines, ...notes.map((n) => `[Comment ${n}]`)].join("\n"));
    }
    if (truncated) break;
  }
  return { text: sections.join("\n\n"), truncated, flags };
}

/** "A".."XFD" for a zero-based column. */
function columnName(col: number): string {
  let out = "";
  for (let n = col + 1; n > 0; n = Math.floor((n - 1) / 26)) out = String.fromCharCode(65 + ((n - 1) % 26)) + out;
  return out;
}

/**
 * A cell's formula text, without the leading "=". A shared formula is written
 * once on its first cell; the other cells take it with their relative
 * references moved by their offset from that cell.
 */
function formulaOf(inner: string, ref: string | undefined, shared: Map<string, { formula: string; ref: string }>): string | undefined {
  const m = /<f\b([^>]*?)(?:\/>|>([\s\S]*?)<\/f>)/.exec(inner);
  if (!m) return undefined;
  const attrs = m[1] ?? "";
  const text = decodeXml(m[2] ?? "").trim();
  if (/\bt="shared"/.test(attrs)) {
    const si = /\bsi="(\d+)"/.exec(attrs)?.[1];
    if (si === undefined) return text || undefined;
    if (text) {
      if (ref) shared.set(si, { formula: text, ref });
      return text;
    }
    const base = shared.get(si);
    if (!base || !ref) return undefined;
    return shiftFormula(base.formula, rowOf(ref) - rowOf(base.ref), columnOf(ref) - columnOf(base.ref));
  }
  return text || undefined;
}

function rowOf(ref: string): number {
  return Number(/\d+$/.exec(ref)?.[0] ?? 1);
}

/** Moves relative A1 references in a formula; text in quotes and absolute parts stay. */
export function shiftFormula(formula: string, rows: number, cols: number): string {
  if (!rows && !cols) return formula;
  return formula
    .split(/("[^"]*"|'[^']*')/)
    .map((part, i) =>
      i % 2
        ? part
        : part.replace(/(^|[^A-Za-z0-9_.$\]])(\$?)([A-Z]{1,3})(\$?)(\d+)(?![\d(A-Za-z_])/g, (whole, pre: string, dc: string, c: string, dr: string, r: string) => {
            const col = dc ? c : columnName(columnOf(c) + cols);
            const row = dr ? r : String(Number(r) + rows);
            return Number(row) < 1 || columnOf(col) < 0 ? whole : `${pre}${dc}${col}${dr}${row}`;
          }),
    )
    .join("");
}

/**
 * " (total row)" when every formula of the row adds up a range of rows above
 * it (or a table column); it also says when a range stops short of the row
 * just above, which leaves the rows between out of the total. "" otherwise.
 */
function totalRowNote(formulas: string[], row: number): string {
  if (!formulas.length) return "";
  let lowest = Infinity;
  for (const f of formulas) {
    const arg = /^(?:SUM\(|SUBTOTAL\(\d+,)(.+)\)$/i.exec(f.replace(/\s+/g, ""))?.[1];
    if (!arg) return "";
    if (/^[A-Za-z_][\w.]*\[[^\]]+\]$/.test(arg)) continue;
    const range = /^\$?[A-Z]{1,3}\$?(\d+):\$?[A-Z]{1,3}\$?(\d+)$/.exec(arg);
    if (!range || Number(range[2]) >= row) return "";
    lowest = Math.min(lowest, Number(range[2]));
  }
  if (lowest < row - 1) {
    const gap = lowest + 1 === row - 1 ? `row ${row - 1} is` : `rows ${lowest + 1}-${row - 1} are`;
    return ` (total row; a sum stops at row ${lowest}, so ${gap} not in it)`;
  }
  return " (total row)";
}

function commentsPart(zip: ZipArchive, sheetPath: string): string | undefined {
  for (const rel of relationships(zip.text(relsPathOf(sheetPath)), sheetPath).values()) {
    if (/\/comments$/.test(rel.type)) return rel.target;
  }
  return undefined;
}

function hasComments(zip: ZipArchive, sheetPath: string): boolean {
  const part = commentsPart(zip, sheetPath);
  return Boolean(part && /<comment\b/.test(zip.text(part) ?? ""));
}

/** "B2: text" per cell comment of a sheet. */
function sheetComments(zip: ZipArchive, sheetPath: string): string[] {
  const part = commentsPart(zip, sheetPath);
  const xml = part ? zip.text(part) : null;
  if (!xml) return [];
  return [...xml.matchAll(/<comment\b([^>]*)>([\s\S]*?)<\/comment>/g)]
    .map((m) => `${attr(m[0], "ref") ?? "?"}: ${runs(m[2] ?? "").replace(/\s+/g, " ").trim()}`)
    .filter((t) => !t.endsWith(": "));
}

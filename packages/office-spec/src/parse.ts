import { checkDeckSpec } from "./check-deck";
import { checkDocumentSpec } from "./check-document";
import { checkWorkbookSpec } from "./check-workbook";
import { type SpecIssue, zodIssues } from "./common";
import { isDateFormat, isoDateSerial } from "./dates";
import { type DeckSpec, DeckSpecSchema } from "./deck";
import { type DocumentSpec, DocumentSpecSchema } from "./document";
import { numberFormatPreset } from "./number-presets";
import { localeConventions } from "./rules";
import { type CellSpec, type TableSpec, type WorkbookSpec, WorkbookSpecSchema } from "./workbook";

export type SpecResult<T> =
  | { ok: true; spec: T; warnings: SpecIssue[] }
  | { ok: false; issues: SpecIssue[] };

/**
 * Schema-validates, normalises (stable ids, `=`-less formulas) and semantically
 * checks a workbook spec. `ok: false` carries every error so the model can fix
 * them in one round.
 */
export function parseWorkbookSpec(input: unknown): SpecResult<WorkbookSpec> {
  const clean = dropForbiddenChars(input);
  const parsed = WorkbookSpecSchema.safeParse(clean.value);
  if (!parsed.success) {
    return { ok: false, issues: zodIssues(parsed.error) };
  }
  const spec = normalizeWorkbookSpec(parsed.data);
  return split(spec, [...clean.issues, ...checkWorkbookSpec(spec)]);
}

export function parseDeckSpec(input: unknown): SpecResult<DeckSpec> {
  const clean = dropForbiddenChars(input);
  const parsed = DeckSpecSchema.safeParse(clean.value);
  if (!parsed.success) {
    return { ok: false, issues: zodIssues(parsed.error) };
  }
  const spec = normalizeDeckSpec(parsed.data);
  return split(spec, [...clean.issues, ...checkDeckSpec(spec)]);
}

export function parseDocumentSpec(input: unknown): SpecResult<DocumentSpec> {
  const clean = dropForbiddenChars(input);
  const parsed = DocumentSpecSchema.safeParse(clean.value);
  if (!parsed.success) {
    return { ok: false, issues: zodIssues(parsed.error) };
  }
  const spec = normalizeDocumentSpec(parsed.data);
  return split(spec, [...clean.issues, ...checkDocumentSpec(spec)]);
}

/** Characters XML 1.0 forbids (most control characters, U+FFFE, U+FFFF) and unpaired surrogates. */
const FORBIDDEN_CHARS = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]|[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g;

/**
 * A copy of the input without the characters an Office file cannot hold.
 * Word and PowerPoint refuse a part with a raw NUL or bell character in it; a
 * model can still send one (JSON allows it). Tab, line feed and carriage return stay.
 */
export function dropForbiddenChars(input: unknown): { value: unknown; issues: SpecIssue[] } {
  let count = 0;
  const walk = (v: unknown): unknown => {
    if (typeof v === "string") {
      return v.replace(FORBIDDEN_CHARS, () => {
        count++;
        return "";
      });
    }
    if (Array.isArray(v)) return v.map(walk);
    if (v && typeof v === "object" && [Object.prototype, null].includes(Object.getPrototypeOf(v))) {
      return Object.fromEntries(Object.entries(v as Record<string, unknown>).map(([k, x]) => [k, walk(x)]));
    }
    return v;
  };
  const value = walk(input);
  const issues: SpecIssue[] = count
    ? [{ path: "(root)", severity: "warning", message: `Removed ${count} control character(s) an Office file cannot hold; check the text still reads right` }]
    : [];
  return { value, issues };
}

function split<T>(spec: T, issues: SpecIssue[]): SpecResult<T> {
  const errors = issues.filter((i) => i.severity === "error");
  if (errors.length > 0) {
    return { ok: false, issues };
  }
  return { ok: true, spec, warnings: issues };
}

/** Allocates `prefix-N` ids that do not collide with ids the model already chose. */
function idAllocator(taken: Iterable<string | undefined>) {
  const used = new Set<string>();
  for (const id of taken) {
    if (id) used.add(id);
  }
  const counters = new Map<string, number>();
  return (prefix: string) => {
    let n = counters.get(prefix) ?? 0;
    let id: string;
    do {
      n++;
      id = `${prefix}-${n}`;
    } while (used.has(id));
    counters.set(prefix, n);
    used.add(id);
    return id;
  };
}

/**
 * Fills missing ids, strips a leading `=` from formulas and turns ISO date strings
 * into date serials (see `dates.ts`). Pure: returns a copy.
 */
export function normalizeWorkbookSpec(written: WorkbookSpec): WorkbookSpec {
  const spec = withFormatPresets(written);
  const next = idAllocator(
    spec.sheets.flatMap((s) => [s.id, ...(s.tables ?? []).map((t) => t.id), ...(s.charts ?? []).map((c) => c.id)]),
  );
  const quote = quoteSheetNames(spec.sheets.map((s) => s.name));
  // "==1" keeps both signs, so the check reports it instead of seeing "=1" turn into a valid "1".
  const stripEq = (f: string) => quote(f.startsWith("=") && !f.startsWith("==") ? f.slice(1) : f);
  const range = (r: string) => quote(r);
  const dateFormat = localeConventions(spec.locale).dateFormat;
  const namedFormat = new Map((spec.styles ?? []).map((s) => [s.id, s.numFmt]));
  return {
    ...spec,
    sheets: spec.sheets.map((sheet) => ({
      ...sheet,
      id: sheet.id ?? next("sheet"),
      cells: sheet.cells.map((c) =>
        c.formula ? { ...c, formula: stripEq(c.formula) } : isoDateCell(c, dateFormat, namedFormat),
      ),
      tables: sheet.tables?.map((t) =>
        isoDateColumns(
          {
            ...t,
            id: t.id ?? next("table"),
            rows: t.rows.map((r) =>
              r.map((c) => (c && typeof c === "object" ? { formula: exactColumns(stripEq(c.formula), t.columns.map((col) => col.header)) } : c)),
            ),
          },
          dateFormat,
        ),
      ),
      charts: sheet.charts?.map((c) => ({
        ...c,
        id: c.id ?? next("chart"),
        ...(c.categories ? { categories: range(c.categories) } : {}),
        series: c.series.map((x) => ({ ...x, values: range(x.values) })),
      })),
    })),
  };
}

/** Every number format preset (`currency:EUR`, `thousands`) as a format code for the workbook locale. */
function withFormatPresets(spec: WorkbookSpec): WorkbookSpec {
  const f = (code: string | undefined) => (code === undefined ? code : numberFormatPreset(code, spec.locale));
  const style = <T extends { numFmt?: string }>(s: T): T => (s.numFmt ? { ...s, numFmt: f(s.numFmt) } : s);
  const axis = <T extends { numFmt?: string } | undefined>(a: T): T => (a?.numFmt ? { ...a, numFmt: f(a.numFmt) } : a);
  return {
    ...spec,
    ...(spec.styles ? { styles: spec.styles.map(style) } : {}),
    sheets: spec.sheets.map((sheet) => ({
      ...sheet,
      cells: sheet.cells.map((c) => (c.style && typeof c.style === "object" ? { ...c, style: style(c.style) } : c)),
      ...(sheet.tables ? { tables: sheet.tables.map((t) => ({ ...t, columns: t.columns.map(style) })) } : {}),
      ...(sheet.charts ? { charts: sheet.charts.map((c) => ({ ...c, ...(c.yAxis ? { yAxis: axis(c.yAxis) } : {}), ...(c.y2Axis ? { y2Axis: axis(c.y2Axis) } : {}) })) } : {}),
    })),
  };
}

/**
 * An ISO date string becomes a serial when the cell shows a date format, or has no
 * format at all (then it gets the locale's date format). A cell with another format
 * (`@` text, money) keeps its text: the model chose that.
 */
function isoDateCell(cell: CellSpec, dateFormat: string, named: ReadonlyMap<string, string | undefined>): CellSpec {
  if (typeof cell.value !== "string") return cell;
  const serial = isoDateSerial(cell.value);
  if (serial === null) return cell;
  if (typeof cell.style === "string") {
    return isDateFormat(named.get(cell.style)) ? { ...cell, value: serial } : cell;
  }
  const numFmt = cell.style?.numFmt;
  if (numFmt === undefined) return { ...cell, value: serial, style: { ...cell.style, numFmt: dateFormat } };
  return isDateFormat(numFmt) ? { ...cell, value: serial } : cell;
}

/**
 * Table twin of `isoDateCell`, per column: a date-format column converts its ISO
 * cells; an unformatted column converts only when every literal in it is an ISO
 * day, and then takes the locale's date format.
 */
function isoDateColumns(table: TableSpec, dateFormat: string): TableSpec {
  let columns = table.columns;
  let rows = table.rows;
  table.columns.forEach((col, k) => {
    const literals = rows.map((r) => r[k]).filter((c) => c !== null && c !== undefined && c !== "" && typeof c !== "object");
    if (literals.length === 0) return;
    const isoOnly = literals.every((c) => typeof c === "string" && isoDateSerial(c) !== null);
    const convert = isDateFormat(col.numFmt) || (col.numFmt === undefined && isoOnly);
    if (!convert || !literals.some((c) => typeof c === "string" && isoDateSerial(c) !== null)) return;
    rows = rows.map((r) => {
      const c = r[k];
      const serial = typeof c === "string" ? isoDateSerial(c) : null;
      if (serial === null) return r;
      const copy = [...r];
      copy[k] = serial;
      return copy;
    });
    if (col.numFmt === undefined) {
      columns = columns.map((c, i) => (i === k ? { ...c, numFmt: dateFormat } : c));
    }
  });
  return columns === table.columns && rows === table.rows ? table : { ...table, columns, rows };
}

export function normalizeDeckSpec(spec: DeckSpec): DeckSpec {
  const next = idAllocator(spec.slides.map((s) => s.id));
  return {
    ...spec,
    slides: spec.slides.map((s) => ({ ...s, id: s.id ?? next("slide") })),
  };
}

/** Fills the page size from the locale: Letter for en-US, A4 elsewhere. Pure: returns a copy. */
export function normalizeDocumentSpec(spec: DocumentSpec): DocumentSpec {
  const size = spec.page.size ?? (spec.lang === "en-US" ? "Letter" : "A4");
  return { ...spec, page: { ...spec.page, size } };
}

/**
 * Quotes sheet names that need quotes where a formula or range writes them
 * bare: `Break-even!B4` reads as the sheet "even" after a minus, so it
 * becomes `'Break-even'!B4`. Names that are plain words stay as written.
 */
export function quoteSheetNames(names: readonly string[]): (formula: string) => string {
  const needs = names.filter((n) => !/^[A-Za-z_][A-Za-z0-9_.]*$/.test(n)).sort((a, b) => b.length - a.length);
  if (!needs.length) return (f) => f;
  const esc = (n: string) => n.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const re = new RegExp(`(?<!['\\w])(${needs.map(esc).join("|")})!`, "gi");
  return (f) => {
    // Leave string literals alone.
    return f
      .split(/("(?:[^"]|"")*")/)
      .map((part, i) => (i % 2 ? part : part.replace(re, (_m, name: string) => `'${names.find((n) => n.toLowerCase() === name.toLowerCase())!.replace(/'/g, "''")}'!`)))
      .join("");
  };
}

/** Structured references (`[@[x]]`, `[@x]`, `T[x]`) spelled with the table's exact header case: the engine matches them case-sensitively. */
export function exactColumns(formula: string, headers: readonly string[]): string {
  const byLower = new Map(headers.map((h) => [h.toLowerCase(), h]));
  const fix = (name: string) => byLower.get(name.toLowerCase()) ?? name;
  return formula
    .replace(/\[@\[([^\]]+)\]\]/g, (_m, n: string) => `[@[${fix(n)}]]`)
    .replace(/\[@([^\[\]]+)\]/g, (m, n: string) => (byLower.has(n.toLowerCase()) ? `[@${fix(n)}]` : m))
    .replace(/([A-Za-z_][\w.]*)\[([^\[\]@#]+)\]/g, (m, t: string, n: string) => (byLower.has(n.toLowerCase()) ? `${t}[${fix(n)}]` : m));
}

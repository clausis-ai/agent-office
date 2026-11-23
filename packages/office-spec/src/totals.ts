// Totals rows and money formatting for the tables in decks and documents. A
// workbook total is a live formula; a slide or page table has no formulas, so
// the compiler adds the sums itself. A column of placeholders gets a total
// placeholder named after its column, so the reader sees which sum is missing.

import { hasPlaceholder } from "./placeholder";

export type PlainCell = string | number | null;

const TOTAL_WORD: Record<string, string> = {
  hu: "Összesen",
  cs: "Celkem",
  sk: "Spolu",
  pl: "Razem",
  sl: "Skupaj",
  hr: "Ukupno",
  sr: "Ukupno",
  de: "Summe",
  fr: "Total",
  es: "Total",
  it: "Totale",
  nl: "Totaal",
  ro: "Total",
  bg: "Общо",
};

/** "Total" in the document language (English when the language has no entry). */
export function totalWord(lang: string): string {
  return TOTAL_WORD[lang.slice(0, 2).toLowerCase()] ?? "Total";
}

/** True when a column holds figures: every filled cell a number, at least two of them. */
export function isSummableColumn(rows: readonly (readonly PlainCell[])[], ci: number): boolean {
  const filled = rows.map((r) => r[ci]).filter((v) => v !== null && v !== undefined && v !== "");
  return filled.length >= 2 && filled.every((v) => typeof v === "number");
}

/** True when a column is all placeholders (at least two). */
function isPlaceholderColumn(rows: readonly (readonly PlainCell[])[], ci: number): boolean {
  const filled = rows.map((r) => r[ci]).filter((v) => v !== null && v !== undefined && v !== "");
  return filled.length >= 2 && filled.every((v) => typeof v === "string" && hasPlaceholder(v));
}

/**
 * Headers of columns whose sum means nothing: a price or rate per unit, an
 * average, a share. Their totals row cell stays empty.
 */
export const PER_UNIT_HEADER =
  /\b(unit|each|per|rate|rates|hourly|daily|average|avg|mean|share|percent|ratio)\b|%|egységár|óradíj|napidíj|átlag|arány|einzelpreis|stückpreis|preis pro|prix unitaire|precio unitario|prezzo unitario|cena jednostkowa|jednotková cena|cena za/i;

const near = (a: number, b: number) => Math.abs(a - b) <= Math.max(0.01, Math.abs(b) * 1e-6);

/**
 * Columns that must not be summed: a per-unit header, or the two factors of a
 * quantity x price = amount relation that holds on every row (only the amount
 * adds up; the sum of quantities of different items means nothing either).
 */
export function perUnitColumns(columns: readonly string[], rows: readonly (readonly PlainCell[])[]): boolean[] {
  const out = columns.map((h) => PER_UNIT_HEADER.test(h));
  const n = columns.length;
  const num = (r: readonly PlainCell[], c: number) => (typeof r[c] === "number" ? (r[c] as number) : null);
  for (let a = 1; a < n; a++)
    for (let b = a + 1; b < n; b++)
      for (let k = 1; k < n; k++) {
        if (k === a || k === b) continue;
        const both = rows.filter((r) => num(r, a) !== null && num(r, b) !== null && num(r, k) !== null);
        if (both.length >= 2 && both.every((r) => near(num(r, a)! * num(r, b)!, num(r, k)!))) {
          out[a] = true;
          out[b] = true;
        }
      }
  return out;
}

/**
 * A finding for a typed totals row (the last row opens with a total word)
 * with a figure under a per-unit header (unit price, rate, average): the sum of unit prices is a meaningless
 * figure next to the real total. Null when there is none.
 */
export function unitPriceTotal(columns: readonly string[], rows: readonly (readonly PlainCell[])[]): string | null {
  if (rows.length < 3) return null;
  const last = rows[rows.length - 1]!;
  if (typeof last[0] !== "string" || !TOTAL_LABEL.test(last[0])) return null;
  for (let c = 1; c < columns.length; c++) {
    const v = last[c];
    if (PER_UNIT_HEADER.test(columns[c]!) && typeof v === "number" && v !== 0) {
      return `The totals row adds up "${columns[c]}", a price or rate per unit; that sum means nothing. Leave that cell empty: a line amount is quantity x unit price, and the total sums the amount column`;
    }
  }
  return null;
}

/** A total row's first cell. */
const TOTAL_LABEL = /\b(total|totals|sum|subtotal|grand total)\b|összesen|summe|gesamt|celkem|spolu|razem|skupaj|ukupno|общо|totale|totaal/i;

/**
 * The totals row for a table: the label in the first column, the sum under
 * every figure column (rounded to the column's decimals), `[[Total <column>]]`
 * under a column of placeholders, and nothing under text. Null when no column
 * can be totalled (a table of names and dates has no total).
 */
export function totalsRow(columns: readonly string[], rows: readonly (readonly PlainCell[])[], label: string): PlainCell[] | null {
  const out: PlainCell[] = columns.map(() => null);
  const per = perUnitColumns(columns, rows);
  let any = false;
  columns.forEach((header, ci) => {
    if (ci === 0 || per[ci]) return;
    if (isSummableColumn(rows, ci)) {
      const sum = rows.reduce((a, r) => a + (typeof r[ci] === "number" ? (r[ci] as number) : 0), 0);
      out[ci] = Number(sum.toPrecision(12));
      any = true;
    } else if (isPlaceholderColumn(rows, ci)) {
      out[ci] = `[[${label} ${header.replace(/\[\[|\]\]/g, "").trim()}]]`;
      any = true;
    }
  });
  if (!any) return null;
  out[0] = label;
  return out;
}

/**
 * A figure as money in the reader's locale: `currency` is an ISO code (EUR,
 * USD, HUF) or a symbol. `en-US` + EUR gives "€1,200", `de-DE` + EUR "1.200 €",
 * `hu-HU` + HUF "1 200 Ft". A symbol that is not a code is put after the
 * figure with a space ("1,200 kr").
 */
export function formatMoney(value: number, currency: string, lang: string, decimals = 0): string {
  const code = currency.trim().toUpperCase();
  if (/^[A-Z]{3}$/.test(code)) {
    try {
      return new Intl.NumberFormat(lang, { style: "currency", currency: code, currencyDisplay: "symbol", minimumFractionDigits: decimals, maximumFractionDigits: decimals }).format(value);
    } catch {
      // Not a currency Intl knows: fall through to the plain form.
    }
  }
  const figure = new Intl.NumberFormat(lang, { minimumFractionDigits: decimals, maximumFractionDigits: decimals }).format(value);
  return `${figure} ${currency.trim()}`;
}

/** Currency codes and symbols a header or label may name, with the code each stands for. */
const CURRENCY_WORDS: readonly [RegExp, string][] = [
  [/(?:^|[^A-Za-z])(EUR|USD|GBP|HUF|CHF|CZK|PLN|RON|SEK|NOK|DKK|JPY|CAD|AUD|BGN|RSD)(?![A-Za-z])/, ""],
  [/€/, "EUR"],
  [/\$/, "USD"],
  [/£/, "GBP"],
  [/(?:^|[^A-Za-z])Ft(?![A-Za-z])/, "HUF"],
];

/** The currency a header or label names ("Budget (EUR)", "Revenue, $"), or undefined. */
export function currencyIn(text: string): string | undefined {
  for (const [re, code] of CURRENCY_WORDS) {
    const m = re.exec(text);
    if (m) return code || m[1];
  }
  return undefined;
}

/** Headers of columns that hold counts, shares or rates, never money. */
const NOT_MONEY = /%|percent|share|rate|ratio|count|number of|no\.|qty|quantity|units|head ?count|people|staff|days|hours|months|years|score/i;

/**
 * The currency each table column shows its figures in: the column header's own
 * ("Budget (EUR)"), else the table's `currency` for figure columns that are not
 * counts or shares; undefined for every other column.
 */
export function moneyColumns(columns: readonly string[], rows: readonly (readonly PlainCell[])[], currency?: string): (string | undefined)[] {
  return columns.map((header, ci) => {
    const figures = rows.some((r) => typeof r[ci] === "number");
    if (!figures) return undefined;
    const own = currencyIn(header);
    if (own) return own;
    return currency && !NOT_MONEY.test(header) ? currency : undefined;
  });
}

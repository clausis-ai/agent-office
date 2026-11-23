import { type CellStyle, currencyIn, formatCellRef, type SheetSpec } from "@vatsonai/office-spec";
import { isAmountFormat } from "./number-formats";

// Currency in the money cells. Models write the unit once, in a header
// ("Budget (EUR)"), a row label ("Opening cash (EUR)") or the corner cell of a
// month table ("EUR"), and give the figures a bare `#,##0`. A finance reader
// expects every amount to carry its currency ("35,000 EUR" in the ref files,
// "€35,000" in an English sheet), so the compiler moves the unit into the
// number format of the figures it labels. Counts, shares and percentages stay
// bare.

type Cell = SheetSpec["cells"][number];

/** Labels of rows and columns that hold counts, shares or rates, never money. */
const NOT_MONEY = /%|percent|share|rate|ratio|growth|count|number of|no\.|qty|quantity|units|head ?count|people|staff|employees|days|hours|months|years|score|margin %/i;

const SYMBOL: Record<string, string> = { EUR: "€", USD: "$", GBP: "£", HUF: "Ft" };

/** True when a format already shows a currency (a symbol, a quoted unit or a locale tag). */
export function hasCurrency(numFmt: string): boolean {
  return /[$€£¥₽₹]|"[^"]*"|\[\$/.test(numFmt);
}

/**
 * `#,##0` with the currency: `"€"#,##0` / `"$"#,##0` in English locales (the
 * symbol before the figure), `#,##0 "€"` / `#,##0 "Ft"` elsewhere, `#,##0 "CHF"`
 * for a code without a symbol. Decimals of the given format are kept.
 */
export function withCurrency(numFmt: string | undefined, code: string, locale: string): string {
  const base = numFmt && isAmountFormat(numFmt) ? numFmt : numFmt && /^0(\.0+)?$/.test(numFmt) ? `#,##${numFmt}` : "#,##0";
  const symbol = SYMBOL[code] ?? code;
  const before = /^en\b/i.test(locale) && (code === "EUR" || code === "USD" || code === "GBP");
  return before ? `"${symbol}"${base}` : `${base} "${symbol}"`;
}

const isText = (c: Cell | undefined) => typeof c?.value === "string" && c.value.trim() !== "" && !c.formula;
const isFigure = (c: Cell) => Boolean(c.formula) || typeof c.value === "number";

/**
 * The currency of a figure cell, from the nearest thing that labels it: the row
 * label to its left, the column header above it, or the corner cell of the
 * header row above (the "EUR" over a month table). Undefined when nothing names
 * one, or when the label says the row is a count or a share.
 */
export function cellCurrency(cells: ReadonlyMap<string, Cell>, row: number, col: number): string | undefined {
  let rowLabel: string | undefined;
  for (let c = col - 1; c >= 0; c--) {
    const cell = cells.get(formatCellRef({ row, col: c }));
    if (isText(cell)) {
      rowLabel = String(cell!.value);
      break;
    }
  }
  if (rowLabel && NOT_MONEY.test(rowLabel)) return undefined;
  const own = rowLabel ? currencyIn(rowLabel) : undefined;
  if (own) return own;
  for (let r = row - 1; r >= Math.max(0, row - 40); r--) {
    const above = cells.get(formatCellRef({ row: r, col }));
    if (above?.role === "header" && isText(above)) {
      const text = String(above.value);
      if (NOT_MONEY.test(text)) return undefined;
      const fromHeader = currencyIn(text);
      if (fromHeader) return fromHeader;
      // The header row's corner cell (first text cell of that row) often holds the unit.
      for (let c = 0; c < col; c++) {
        const corner = cells.get(formatCellRef({ row: r, col: c }));
        if (isText(corner)) return currencyIn(String(corner!.value)) && String(corner!.value).trim().length <= 12 ? currencyIn(String(corner!.value)) : undefined;
      }
      return undefined;
    }
  }
  return undefined;
}

/**
 * The cell's style with its currency in the number format, when it is a figure
 * whose label names a currency and whose format is an amount (or none) without
 * one. Every other cell comes back unchanged.
 */
export function moneyStyle(style: CellStyle, cell: Cell, cells: ReadonlyMap<string, Cell>, row: number, col: number, locale: string): CellStyle {
  if (!isFigure(cell)) return style;
  const fmt = style.numFmt;
  if (fmt && (hasCurrency(fmt) || !(isAmountFormat(fmt) || /^0(\.0+)?$/.test(fmt)))) return style;
  if (!fmt && cell.formula) return style; // a formula's unit is unknown without a format (it may be a count or a share)
  const code = cellCurrency(cells, row, col);
  return code ? { ...style, numFmt: withCurrency(fmt, code, locale) } : style;
}

/** A table column's format with the currency its header names, when it is an amount format (or none) over figures. */
export function columnMoneyFormat(header: string, numFmt: string | undefined, figures: boolean, locale: string): string | undefined {
  if (!figures || NOT_MONEY.test(header)) return numFmt;
  if (numFmt && (hasCurrency(numFmt) || !(isAmountFormat(numFmt) || /^0(\.0+)?$/.test(numFmt)))) return numFmt;
  const code = currencyIn(header);
  return code ? withCurrency(numFmt, code, locale) : numFmt;
}

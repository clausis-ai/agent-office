// Default number formats for finance sheets. A model writes `$#,##0` or
// `#,##0 "EUR"`: one section, so a loss shows as -1,200 and nothing as 0. A
// finance reader expects the accounting style: (1,200) for a loss in English
// locales, a dash for zero, thousands separators. Other locales keep their
// minus sign and get the dash. Formats that already have sections, and
// percent, date, text and scientific formats, are left as written.

/** Splits a format code into quoted/escaped/bracketed parts (kept) and code parts. */
function segments(numFmt: string): { text: string; literal: boolean }[] {
  const out: { text: string; literal: boolean }[] = [];
  const re = /"[^"]*"|\\.|\[[^\]]*\]|_.|\*./g;
  let last = 0;
  for (const m of numFmt.matchAll(re)) {
    if (m.index > last) out.push({ text: numFmt.slice(last, m.index), literal: false });
    out.push({ text: m[0], literal: true });
    last = m.index + m[0].length;
  }
  if (last < numFmt.length) out.push({ text: numFmt.slice(last), literal: false });
  return out;
}

/** The format's code without its literal parts. */
const codeOf = (numFmt: string) =>
  segments(numFmt)
    .filter((s) => !s.literal)
    .map((s) => s.text)
    .join("");

/** A money or amount format with one section: digits, no %, date, text or exponent. */
export function isAmountFormat(numFmt: string): boolean {
  if (numFmt.includes(";")) return false;
  const code = codeOf(numFmt);
  if (!/0/.test(code) || /[%@]|E[+-]|[yYmMdDhHsS]|General/i.test(code)) return false;
  const currency = /[$€£¥₽₹]/.test(code) || segments(numFmt).some((s) => s.literal && (s.text.startsWith('"') || s.text.startsWith("[$")));
  return code.includes("#,#") || currency;
}

/**
 * `$#,##0` -> `$#,##0_);($#,##0);"-"_)` in English locales (the `_)` keeps
 * figures aligned with the closing parenthesis), `#,##0 "EUR"` ->
 * `#,##0 "EUR";-#,##0 "EUR";"-"` elsewhere. A currency format without
 * thousands separators gets them. Anything else comes back unchanged.
 */
export function accountingFormat(numFmt: string, locale: string): string {
  if (!isAmountFormat(numFmt)) return numFmt;
  let f = numFmt;
  if (!codeOf(f).includes("#,#")) {
    // First digit run of the code part: 0 / 0.00 -> #,##0 / #,##0.00.
    let done = false;
    f = segments(f)
      .map((s) => {
        if (s.literal || done) return s.text;
        const next = s.text.replace(/(?<![#,0])0/, "#,##0");
        done = next !== s.text;
        return next;
      })
      .join("");
  }
  if (/^en\b/i.test(locale)) return `${f}_);(${f});"-"_)`;
  return `${f};-${f};"-"`;
}

const PERCENT = /^0(?:\.(0+))?%$/;

/** Most decimals among the plain percent formats (0%, 0.0%, ...) given; null when there are none. */
export function percentDecimals(formats: Iterable<string | undefined>): number | null {
  let max: number | null = null;
  for (const f of formats) {
    const m = f ? PERCENT.exec(f) : null;
    if (m) max = Math.max(max ?? 0, m[1]?.length ?? 0);
  }
  return max;
}

/** A plain percent format at `decimals`; other formats unchanged. */
export function percentFormat(numFmt: string, decimals: number | null): string {
  if (decimals === null || !PERCENT.test(numFmt)) return numFmt;
  return decimals > 0 ? `0.${"0".repeat(decimals)}%` : "0%";
}

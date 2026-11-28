import { localeConventions, localeTag } from "./rules";

// Number format presets: words a model can write instead of format codes
// (`currency:EUR`, `thousands`, `percent:1`), turned into codes for the
// workbook locale when the spec is parsed. A real format code passes through.

const CURRENCY_OF_LOCALE: Record<string, string> = {
  "en-US": "USD",
  "en-GB": "GBP",
  "hu-HU": "HUF",
  "cs-CZ": "CZK",
  "pl-PL": "PLN",
  "ro-RO": "RON",
  "sr-RS": "RSD",
};

/** Symbol, and whether it goes before the number in English. */
const SYMBOL: Record<string, string> = { USD: "$", EUR: "€", GBP: "£", HUF: "Ft", CZK: "Kč", PLN: "zł", RON: "lei", RSD: "din.", CHF: "CHF", JPY: "¥", BGN: "лв" };
const NO_DECIMALS = new Set(["HUF", "JPY", "RSD", "CZK"]);

/** The preset names `numberFormatPreset` knows. */
export const NUMBER_FORMAT_PRESETS = ["currency", "thousands", "millions", "percent", "integer", "decimal", "date"] as const;

/** A preset (`currency:EUR`, `percent:1`, ...) as an Excel format code for `locale`; anything else unchanged. */
export function numberFormatPreset(code: string, locale: string): string {
  const m = /^(currency|thousands|millions|percent|integer|decimal|date)(?::([A-Za-z]{3}))?(?::(\d))?$|^(percent|decimal|thousands|millions):(\d)$/.exec(code.trim());
  if (!m) return code;
  const tag = localeTag(locale);
  const english = tag.startsWith("en");
  const name = m[1] ?? m[4]!;
  const digits = m[3] ?? m[5];
  const dec = (n: number) => (n > 0 ? `.${"0".repeat(n)}` : "");
  switch (name) {
    case "currency": {
      const cur = (m[2] ?? CURRENCY_OF_LOCALE[tag] ?? "EUR").toUpperCase();
      const n = digits !== undefined ? Number(digits) : NO_DECIMALS.has(cur) ? 0 : 2;
      const sym = SYMBOL[cur] ?? cur;
      if (english && /^[$€£¥]$/.test(sym)) return `"${sym}"#,##0${dec(n)}`;
      return `#,##0${dec(n)} "${sym}"`;
    }
    case "thousands":
      return `#,##0${dec(digits !== undefined ? Number(digits) : 1)},"k"`;
    case "millions":
      return `#,##0${dec(digits !== undefined ? Number(digits) : 1)},,"M"`;
    case "percent":
      return `0${dec(digits !== undefined ? Number(digits) : 0)}%`;
    case "integer":
      return "#,##0";
    case "decimal":
      return `#,##0${dec(digits !== undefined ? Number(digits) : 2)}`;
    case "date":
      return localeConventions(tag).dateFormat;
  }
  return code;
}

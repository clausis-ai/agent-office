// Date cells. A real Excel date is a serial number under a date format; the model
// cannot be trusted to compute serials, so the prompt asks for ISO strings
// (`2026-11-14`, optionally `2026-11-14T09:30`) and `normalizeWorkbookSpec` turns
// them into serials where the cell is meant to be a date. Locale-typed day text
// (`2026.11.14.`, `14.11.2026`) is left alone and warned about: its order is
// ambiguous across locales, so guessing could silently swap day and month.

const ISO_DATE = /^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2})(?::(\d{2}))?)?$/;

const DAY_MS = 86_400_000;
/** Excel's 1900 epoch shifted past its phantom 1900-02-29: right for every day from 1900-03-01. */
const EPOCH_MS = Date.UTC(1899, 11, 30);
const FIRST_SAFE_MS = Date.UTC(1900, 2, 1);

/** Excel serial for an ISO date or date-time string, or null when it is not a real calendar day. */
export function isoDateSerial(text: string): number | null {
  const m = ISO_DATE.exec(text.trim());
  if (!m) return null;
  const [y, mo, d, h = "0", mi = "0", s = "0"] = m.slice(1);
  const year = Number(y);
  const month = Number(mo);
  const day = Number(d);
  const ms = Date.UTC(year, month - 1, day);
  const back = new Date(ms);
  if (back.getUTCFullYear() !== year || back.getUTCMonth() !== month - 1 || back.getUTCDate() !== day) return null;
  if (ms < FIRST_SAFE_MS) return null;
  const hours = Number(h);
  const minutes = Number(mi);
  const seconds = Number(s);
  if (hours > 23 || minutes > 59 || seconds > 59) return null;
  const serial = (ms - EPOCH_MS) / DAY_MS + (hours * 3600 + minutes * 60 + seconds) / 86_400;
  return Math.round(serial * 1e9) / 1e9;
}

/** True when an Excel number format shows a date or a time (`yyyy.mm.dd.`, `d.m.yyyy`, `hh:mm`). */
export function isDateFormat(numFmt: string | undefined): boolean {
  if (!numFmt) return false;
  // Drop quoted literals, escaped characters and [colour]/[locale] sections, keep [h] elapsed time.
  const code = numFmt
    .replace(/"[^"]*"/g, "")
    .replace(/\\./g, "")
    .replace(/\[(?![hms]+\])[^\]]*\]/gi, "");
  return /[ydhs]/i.test(code);
}

/** Text that reads as a calendar day but is not ISO: 2026.11.14., 14.11.2026, 2026. november 14. */
const LOCAL_DATE_TEXT =
  /^(\d{4}\s?[./]\s?\d{1,2}\s?[./]\s?\d{1,2}\.?|\d{4}\s?-\s?\d{1,2}\s?-\s?\d{1,2}|\d{1,2}\s?[.\-/]\s?\d{1,2}\s?[.\-/]\s?\d{4}\.?|\d{4}\.\s+[a-záéíóöőúüűčšžřěýťňľĺôäśćęąłńźżăâîșțđ]+\s+\d{1,2}\.?)$/i;

/** A day written as locale text instead of an ISO string or a serial. */
export function looksLikeDateText(text: string): boolean {
  const t = text.trim();
  return !ISO_DATE.test(t) && LOCAL_DATE_TEXT.test(t);
}

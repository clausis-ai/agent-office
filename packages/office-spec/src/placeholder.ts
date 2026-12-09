// Placeholders: values the brief did not give, which the user fills in later.
// Two ways to mark one, in every format:
// - text: `[[Amount]]` anywhere in a text (cell, run, bullet, table cell);
// - a flag: `placeholder: true` on a workbook cell or a document run.
// The compilers show a placeholder as `[[Amount]]` in a marked style (workbook:
// pale rose fill, dark red text and a "Placeholder" comment; deck and document: a
// bold dark red run on a pale rose shading), and the tools report how many a file holds.

/** `[[...]]` around up to 200 characters with no brackets inside. */
export const PLACEHOLDER_PATTERN = /\[\[([^[\]]{1,200})\]\]/g;

export interface TextPart {
  text: string;
  placeholder: boolean;
}

/** Splits text at its `[[...]]` marks; a placeholder part keeps its `[[inner]]` (the form requests and users search for). */
export function splitPlaceholders(text: string): TextPart[] {
  const out: TextPart[] = [];
  let last = 0;
  for (const m of text.matchAll(PLACEHOLDER_PATTERN)) {
    if (m.index > last) out.push({ text: text.slice(last, m.index), placeholder: false });
    out.push({ text: `[[${m[1]}]]`, placeholder: true });
    last = m.index + m[0].length;
  }
  if (last < text.length || out.length === 0) out.push({ text: text.slice(last), placeholder: false });
  return out;
}

/** True when the text holds at least one `[[...]]` mark. */
export function hasPlaceholder(text: string): boolean {
  return new RegExp(PLACEHOLDER_PATTERN.source).test(text);
}

/** Text as shown in the file: `[[x]]` stays `[[x]]`, so a reader (and Find) sees the marker the request used. */
export function showPlaceholders(text: string): string {
  return text;
}

/**
 * Placeholders in a parsed spec of any kind: every `[[...]]` in a string, and
 * every object flagged `placeholder: true` (its own texts are not counted again).
 */
export function countPlaceholders(spec: unknown): number {
  if (typeof spec === "string") return spec.match(PLACEHOLDER_PATTERN)?.length ?? 0;
  if (Array.isArray(spec)) return spec.reduce((n: number, v) => n + countPlaceholders(v), 0);
  if (spec && typeof spec === "object") {
    if ((spec as { placeholder?: unknown }).placeholder === true) return 1;
    // A formula's `T[[Col]]` and `T[[#This Row],[Col]]` are structured references, not placeholders.
    return Object.entries(spec).reduce((n: number, [k, v]) => (k === "formula" ? n : n + countPlaceholders(v)), 0);
  }
  return 0;
}

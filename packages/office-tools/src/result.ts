// What a create tool returns and the text the model sees for it, plus the
// placeholder count and today's date line every create result carries.

import { countPlaceholders } from "@vatsonai/office-spec";

import { kib } from "./files";
import { type Finding, formatFindingLines } from "./findings";
import type { SavedFile } from "./host";

/** What a create tool returns. Channels and hooks get all of it; the model gets `modelText`. */
export type CreateOutput =
  | {
      ok: true;
      file: SavedFile;
      /** One or two lines: what the file holds. */
      summary: string;
      /** Workbooks: the sheets as text with computed formula results, so the model can check them. */
      values?: string;
      /** Today's date from the runtime clock and the date rule. */
      today?: string;
      /** Marked placeholders (`[[Amount]]`) in the file: facts the person still has to give. */
      placeholders?: number;
      /** Their names, without repeats, shown as `[Amount]`. */
      placeholderNames?: string[];
      findings: Finding[];
      omittedFindings: number;
    }
  | {
      ok: false;
      /** Why no file was made; the spec needs fixing. */
      summary: string;
      today?: string;
      findings: Finding[];
      omittedFindings: number;
    };

/** The text the model sees for a create result. */
export function createResultText(out: CreateOutput): string {
  const parts: string[] = [];
  if (out.ok) {
    parts.push(`Created ${out.file.filename} (${kib(out.file.size)})${out.file.path ? ` at ${out.file.path}` : ""}.`, out.summary);
    if (out.values) parts.push("Computed values. Compare each row with its label and the request; if a number is wrong, fix the formula and call again:", out.values);
  } else {
    parts.push(`No file was created. ${out.summary}`);
  }
  if (out.today) parts.push(out.today);
  if (out.ok && out.placeholders) {
    const names = out.placeholderNames ?? [];
    const more = names.length > 8 ? ` and ${names.length - 8} more` : "";
    parts.push(`Placeholders (${out.placeholders}): ${names.slice(0, 8).join(", ")}${more}. Tell the person which facts they still need to give. Keep a placeholder only where the request has no fact for it.`);
  }
  if (out.findings.length > 0) {
    parts.push(
      out.ok
        ? "Fix these before you give the file to the person: change the spec and call this tool again with the same file name until none is left (the file is binary: do not edit it with other tools). If one cannot be fixed, tell the person which one and why."
        : "Fix these and call again:",
    );
    parts.push(formatFindingLines(out.findings, out.omittedFindings));
  } else if (out.ok) {
    parts.push("No findings.");
  }
  if (out.ok && /\.(pptx|xlsx|docx)$/.test(out.file.filename)) parts.push(`Call preview_file on ${out.file.path || out.file.filename} to check the layout before you deliver.`);
  return parts.join("\n");
}

// Keys whose strings a reader does not see as text: formulas (structured refs
// use brackets), cell refs, ranges, image sources, formats, colours.
const NOT_TEXT = new Set(["formula", "ref", "at", "values", "src", "range", "anchor", "format", "numberFormat", "color", "accent", "icon", "icons", "rowsFrom", "source"]);

/** Every visible string in a spec, with formulas, refs and ranges left out. */
function texts(x: unknown, key = "", out: string[] = []): string[] {
  if (typeof x === "string") {
    if (!NOT_TEXT.has(key)) out.push(x);
  } else if (Array.isArray(x)) {
    for (const v of x) texts(v, key, out);
  } else if (x && typeof x === "object") {
    for (const [k, v] of Object.entries(x)) texts(v, k, out);
  }
  return out;
}

/** `[[Amount]]`, the spec's placeholder mark; a single `[Amount]` counts too. */
const PLACEHOLDER = /\[\[?([^[\]\n]{1,200})\]\]?/g;
const YEAR = /(?<![\d,.-])(?:19|20)\d\d(?![\d,%]|\.\d)/g;

/** Marked placeholders in a spec or in rows: how many, and their names in order without repeats. */
export function placeholdersIn(spec: unknown): { placeholders: number; placeholderNames: string[] } {
  const found = texts(spec).flatMap((t) => [...t.matchAll(PLACEHOLDER)].map((m) => `[${m[1]}]`));
  // `placeholder: true` cells and runs count too.
  return { placeholders: Math.max(found.length, countPlaceholders(spec)), placeholderNames: [...new Set(found)] };
}

/**
 * Today's date from the runtime clock in the host's locale and the date
 * rule, plus the years in the file before this one: a model that assumes a
 * year often takes one from its training data.
 */
export function todayLine(spec: unknown, locale: string, now = new Date()): string {
  let date: string;
  try {
    date = new Intl.DateTimeFormat(locale, { dateStyle: "full" }).format(now);
  } catch {
    date = new Intl.DateTimeFormat("en-US", { dateStyle: "full" }).format(now);
  }
  const year = now.getFullYear();
  const iso = `${year}-${String(now.getMonth() + 1).padStart(2, "0")}-${String(now.getDate()).padStart(2, "0")}`;
  const past = [...new Set(texts(spec).flatMap((t) => (t.replace(PLACEHOLDER, " ").match(YEAR) ?? []).map(Number)))].filter((y) => y < year).sort();
  const line = `Today is ${date} (${iso}). Never assume a year: use the dates in the request, or today's.`;
  return past.length ? `${line} The file names ${past.join(", ")}: keep a year only if the request gives it.` : line;
}

/**
 * Drops the "placeholder text" warnings for bracketed text: `[[Amount]]` is the
 * marked way to show a missing fact, counted apart in `placeholders`. Other
 * fill-in text (TBD, lorem ipsum) stays a warning. Also drops the long-figure
 * warning for a stat whose value is a placeholder.
 */
export function withoutBracketFindings<T extends { message: string }>(findings: readonly T[]): T[] {
  // A placeholder in a stat is not a long figure either.
  return findings.filter((f) => !/^Placeholder text "\[/.test(f.message) && !/^"\[[^"]*\]" is long for a big number/.test(f.message));
}

import type { PreviewFinding } from "./types";

/** What level 1 of one format hands to `previewFile`. */
export interface PreviewDraft {
  count: number;
  outline: string[];
  findings: PreviewFinding[];
}

/** `[[Amount]]`, the way the compilers show a placeholder (the form the request uses). */
const PLACEHOLDER = /\[\[([^[\]\n]{1,200})\]\]/g;

/** One info finding per place that holds marked placeholders, with their names. */
export function placeholderFindings(texts: readonly { text: string; location: string }[]): PreviewFinding[] {
  const by = new Map<string, string[]>();
  for (const { text, location } of texts) {
    for (const m of text.matchAll(PLACEHOLDER)) by.set(location, [...(by.get(location) ?? []), `[[${m[1]}]]`]);
  }
  return [...by].map(([location, names]) => ({
    id: "placeholder",
    severity: "info",
    location,
    message: `${names.length} placeholder${names.length === 1 ? "" : "s"} for the person to fill: ${[...new Set(names)].slice(0, 6).join(", ")}${names.length > 6 ? ", ..." : ""}.`,
    fix: "Keep them where the request gives no fact; tell the person which facts are missing.",
    level: 1,
  }));
}

/** Fonts every Office install and LibreOffice have, or substitute metric-compatible ones for. */
const SAFE_FONTS = new Set(
  [
    "Arial",
    "Calibri",
    "Calibri Light",
    "Cambria",
    "Aptos",
    "Aptos Display",
    "Helvetica",
    "Times New Roman",
    "Georgia",
    "Verdana",
    "Tahoma",
    "Trebuchet MS",
    "Segoe UI",
    "Courier New",
    "Consolas",
    "Garamond",
    "Liberation Sans",
    "Liberation Serif",
    "DejaVu Sans",
    "Symbol",
    "Wingdings",
  ].map((f) => f.toLowerCase()),
);

/** A warning for each font that is neither widely installed nor embedded in the file. */
export function fontFindings(fonts: Iterable<string>, embedded: ReadonlySet<string> = new Set()): PreviewFinding[] {
  return [...new Set(fonts)]
    .filter((f) => f && !f.startsWith("+") && !SAFE_FONTS.has(f.toLowerCase()) && !embedded.has(f))
    .map((f) => ({
      id: "font-unknown",
      severity: "warning",
      location: "file",
      message: `The font "${f}" is not embedded and may be missing on the reader's computer; another font with other widths replaces it.`,
      fix: "Use a common font in the theme (Arial, Calibri, Aptos, Georgia).",
      level: 1,
    }));
}

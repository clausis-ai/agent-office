// Templates and writing-style checks for the create tools: load the template
// file through the host, check it is the right kind, and turn a spec's text
// into pieces `checkWritingStyle` can judge against the template's profile.

import type { DeckSpec, DocumentSpec, Inline, WorkbookSpec } from "@vatsonai/office-spec";
import type { StyleProfile, WritingText } from "@vatsonai/office-style";

import type { Finding } from "./findings";
import { readInput, type ToolHost } from "./host";

/** Largest template file read (same cap as `read_text`). */
export const MAX_TEMPLATE_BYTES = 50 * 1024 * 1024;

export type TemplateLoad = { ok: true; bytes: Uint8Array; profile: StyleProfile } | { ok: false; error: string };

/** Reads a template through the host and profiles it; an error string when it is missing or of the wrong kind. */
export async function loadTemplate(host: ToolHost, path: string, kind: "docx" | "pptx" | "xlsx"): Promise<TemplateLoad> {
  const read = await readInput(host, path, MAX_TEMPLATE_BYTES, "template file");
  if (!read.ok) return read;
  const { bytes } = read;
  const { extractStyle, styleKind } = await import("@vatsonai/office-style");
  try {
    const found = styleKind(bytes);
    if (found !== kind) return { ok: false, error: `The template must be a .${kind} file; ${path} is ${found ? `a .${found} file` : "not an Office file"}.` };
    return { ok: true, bytes, profile: extractStyle(bytes) };
  } catch (error) {
    return { ok: false, error: `The template cannot be read: ${(error as Error).message}` };
  }
}

const inlineText = (i: Inline) => (typeof i === "string" ? i : i.map((r) => (typeof r === "string" ? r : r.text)).join(""));

export function documentPieces(spec: DocumentSpec): WritingText[] {
  const out: WritingText[] = [];
  spec.blocks.forEach((b, i) => {
    const path = `blocks[${i}]`;
    if (b.kind === "heading") out.push({ path, role: "heading", text: b.text });
    else if (b.kind === "paragraph") out.push({ path, role: "paragraph", text: inlineText(b.text) });
    else if (b.kind === "list") b.items.forEach((item, j) => out.push({ path: `${path}.items[${j}]`, role: "bullet", text: inlineText(typeof item === "object" && !Array.isArray(item) ? item.text : (item as Inline)) }));
  });
  return out;
}

export function deckPieces(spec: DeckSpec): WritingText[] {
  const out: WritingText[] = [];
  const bullet = (b: string | { text: string }) => (typeof b === "string" ? b : b.text);
  spec.slides.forEach((s, i) => {
    const path = `slides[${i}]`;
    if (s.kind !== "title" && s.kind !== "closing") out.push({ path: `${path}.title`, role: "heading", text: s.title });
    if (s.kind === "bullets") s.bullets.forEach((b, j) => out.push({ path: `${path}.bullets[${j}]`, role: "bullet", text: bullet(b) }));
    if (s.kind === "twoColumn") for (const side of ["left", "right"] as const) s[side].bullets.forEach((b, j) => out.push({ path: `${path}.${side}.bullets[${j}]`, role: "bullet", text: bullet(b) }));
    if (s.kind === "chart" && s.takeaway) out.push({ path: `${path}.takeaway`, role: "paragraph", text: s.takeaway });
    if (s.kind === "imageText") {
      if (s.body) out.push({ path: `${path}.body`, role: "paragraph", text: s.body });
      (s.bullets ?? []).forEach((b, j) => out.push({ path: `${path}.bullets[${j}]`, role: "bullet", text: bullet(b) }));
    }
  });
  return out;
}

/** Workbook text worth checking: notes and other long text cells. */
export function workbookPieces(spec: WorkbookSpec): WritingText[] {
  const out: WritingText[] = [];
  spec.sheets.forEach((sheet, i) =>
    (sheet.cells ?? []).forEach((c, j) => {
      if (typeof c.value === "string" && c.value.split(/\s+/).length >= 6) out.push({ path: `sheets[${i}].cells[${j}]`, role: "paragraph", text: c.value });
    }),
  );
  return out;
}

/** Writing-style findings for the text, against the template's profile. */
export async function writingFindings(pieces: readonly WritingText[], profile: StyleProfile): Promise<Finding[]> {
  const { checkWritingStyle } = await import("@vatsonai/office-style");
  return checkWritingStyle(pieces, profile, { max: 15 }).map((f) => ({ severity: f.severity, path: f.path, message: f.message, rule: f.rule }));
}

/** The template's notes as one summary sentence. */
export const templateLine = (path: string, notes: readonly string[] | undefined) => `Template ${path.split("/").pop()}${notes?.length ? `: ${notes.join(" ")}` : "."}`;

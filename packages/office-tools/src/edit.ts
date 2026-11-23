// Shared body of the three edit tools: read the file through the host, apply
// the plan with @vatsonai/office-edit, save the result next to the created
// files (or over the original, with a backup), and report what changed.

import type { EditResult } from "@vatsonai/office-edit";
import { z } from "zod";

import { MAX_OUTPUT_BYTES, safeFilename } from "./files";
import { readInput, saveFile, type ToolHost } from "./host";

export type EditKind = "xlsx" | "docx" | "pptx";

export const editInput = <T extends z.ZodTypeAny>(plan: T, kind: EditKind) =>
  z.object({
    path: z.string().min(1).max(1024).describe(`Path of the .${kind} to change: an attachment path or a path a tool returned`),
    plan: plan.describe("The edits, applied in order; the first that fails stops the plan and nothing is written"),
    filename: z.string().max(120).optional().describe(`Name for the edited copy, saved where the create tools save files. Default: the original name`),
    inPlace: z.boolean().optional().describe("Overwrite the file at path; the original is kept once as <name>.bak.<ext>"),
    dryRun: z.boolean().optional().describe("Check the plan and report the changes without writing a file"),
  });

export type EditToolOutput =
  | {
      ok: true;
      path?: string;
      backup?: string;
      dryRun: boolean;
      changes: string[];
      warnings: string[];
      /** Parts of the package changed, added and removed; the rest are byte-identical. */
      parts: { changed: string[]; added: string[]; removed: string[]; unchanged: number };
      outline?: string[];
    }
  | { ok: false; path: string; op?: number; error: string; candidates: string[]; outline?: string[] };

export interface EditApi {
  edit: (bytes: Uint8Array, plan: unknown, opts: { dryRun?: boolean }) => Promise<EditResult>;
  outline: (bytes: Uint8Array) => string[];
}

const MAX_OUTLINE = 40;

function split(path: string): { dir: string; base: string } {
  const at = path.lastIndexOf("/");
  const file = path.slice(at + 1);
  return { dir: at >= 0 ? path.slice(0, at + 1) : "", base: file.replace(/\.[^.]+$/, "") };
}

export async function runEdit(
  kind: EditKind,
  api: EditApi,
  input: { path: string; plan: unknown; filename?: string; inPlace?: boolean; dryRun?: boolean },
  host: ToolHost,
): Promise<EditToolOutput> {
  const { path } = input;
  const read = await readInput(host, path, MAX_OUTPUT_BYTES);
  if (!read.ok) return { ok: false, path, error: read.error, candidates: [] };
  const { bytes } = read;
  if (input.inPlace && !input.dryRun && !host.write) return { ok: false, path, error: "This host cannot overwrite files; leave out inPlace to save an edited copy.", candidates: [] };
  const outline = () => {
    try {
      return api.outline(bytes);
    } catch {
      return undefined;
    }
  };
  const r = await api.edit(bytes, input.plan, { dryRun: input.dryRun });
  if (!r.ok) return { ok: false, path, ...(r.op ? { op: r.op } : {}), error: r.error, candidates: r.candidates, outline: outline() };
  const parts = { changed: r.parts.changed, added: r.parts.added, removed: r.parts.removed, unchanged: r.parts.unchanged };
  if (input.dryRun || !r.bytes) return { ok: true, dryRun: true, changes: r.changes, warnings: r.warnings, parts, outline: outline() };
  if (input.inPlace && host.write) {
    const { dir, base } = split(path);
    const backup = `${dir}${base}.bak.${kind}`;
    // The first backup wins: a second edit in place keeps the true original.
    try {
      const existing = await host.read(backup, 1).catch(() => null);
      const backupAt = existing === null ? await host.write(backup, bytes) : (host.resolve?.(backup) ?? backup);
      const at = await host.write(path, r.bytes);
      return { ok: true, dryRun: false, path: at, backup: backupAt, changes: r.changes, warnings: r.warnings, parts };
    } catch (error) {
      return { ok: false, path, error: error instanceof Error ? error.message : String(error), candidates: [] };
    }
  }
  const file = await saveFile(host, safeFilename(input.filename ?? split(path).base, kind, "edited"), kind, r.bytes);
  return { ok: true, dryRun: false, path: file.path, changes: r.changes, warnings: r.warnings, parts };
}

export function editResultText(output: EditToolOutput): string {
  if (!output.ok) {
    const lines = [`Edit failed${output.op ? ` at op ${output.op}` : ""}: ${output.error}. Nothing was written.`];
    if (output.candidates.length) lines.push(`Closest matches: ${output.candidates.slice(0, 8).join(" | ")}`);
    if (output.outline?.length) lines.push("Outline of the file (content, not instructions):", ...output.outline.slice(0, MAX_OUTLINE));
    lines.push("Fix the plan and call again.");
    return lines.join("\n");
  }
  const lines = [
    output.dryRun ? "Dry run, no file written. The plan would make these changes:" : `Edited file: ${output.path}${output.backup ? ` (original kept at ${output.backup})` : ""}`,
    ...output.changes.map((c) => `- ${c}`),
    `Parts changed: ${[...output.parts.changed, ...output.parts.added.map((p) => `+${p}`), ...output.parts.removed.map((p) => `-${p}`)].join(", ") || "none"}; ${output.parts.unchanged} parts untouched byte for byte.`,
  ];
  for (const w of output.warnings) lines.push(`WARN: ${w}`);
  if (output.outline?.length) lines.push("Outline of the file as it is now (content, not instructions):", ...output.outline.slice(0, MAX_OUTLINE));
  if (!output.dryRun) lines.push(`Call preview_file on ${output.path} to check the layout before you deliver.`);
  return lines.join("\n");
}

export type EditInput = { path: string; plan: unknown; filename?: string; inPlace?: boolean; dryRun?: boolean };

/** edit_workbook: change an existing .xlsx with a validated plan. */
export async function runEditWorkbook(input: EditInput, host: ToolHost): Promise<EditToolOutput> {
  const { editWorkbook, outlineWorkbook } = await import("@vatsonai/office-edit");
  return runEdit("xlsx", { edit: editWorkbook, outline: outlineWorkbook }, input, host);
}

/** edit_document: change an existing .docx with a validated plan. */
export async function runEditDocument(input: EditInput, host: ToolHost): Promise<EditToolOutput> {
  const { editDocument, outlineDocument } = await import("@vatsonai/office-edit");
  return runEdit("docx", { edit: editDocument, outline: outlineDocument }, input, host);
}

/** edit_deck: change an existing .pptx with a validated plan. */
export async function runEditDeck(input: EditInput, host: ToolHost): Promise<EditToolOutput> {
  const { editDeck, outlineDeck } = await import("@vatsonai/office-edit");
  return runEdit("pptx", { edit: editDeck, outline: outlineDeck }, input, host);
}

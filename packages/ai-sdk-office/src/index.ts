// AI SDK tools for Office files: officeTools() returns the eleven tools for
// generateText / streamText, officeSystemPrompt is the guidance text. The
// schemas are zod 4; zodSchema() turns them into the AI SDK's schema type,
// which both ai 6 and ai 7 accept.

import { resolve } from "node:path";

import {
  createDeckInput,
  createDocumentInput,
  type CreateOutput,
  createResultText,
  createWorkbookInput,
  decodeBase64,
  editDeckInput,
  editDocumentInput,
  editResultText,
  type EditToolOutput,
  editWorkbookInput,
  exportPdfInput,
  exportPdfResultText,
  type ExportPdfToolOutput,
  extractStyleInput,
  extractStyleResultText,
  type ExtractStyleOutput,
  type Finding,
  folderHost,
  GENERIC_WORDING,
  MAX_READ_BYTES,
  MEDIA_TYPES,
  type OutputKind,
  officeGuide,
  previewFileInput,
  previewResultText,
  type PreviewToolOutput,
  readChangesInput,
  readFormulasInput,
  readKindInput,
  readResultText,
  type ReadKind,
  runCreateDeck,
  runCreateDocument,
  runCreateWorkbook,
  runEditDeck,
  runEditDocument,
  runEditWorkbook,
  runExportPdf,
  runExtractStyle,
  runPreviewFile,
  runReadFile,
  runReadText,
  runWriteCsv,
  type ToolHost,
  type ToolName,
  toolDescription,
  writeCsvInput,
} from "@vatsonai/office-tools";
import { type Tool, tool, zodSchema } from "ai";
import { z } from "zod";

/** A file a create tool made. */
export interface OfficeFile {
  kind: OutputKind;
  /** Safe file name with extension, e.g. `Cash-plan.xlsx`. */
  filename: string;
  mediaType: string;
  size: number;
  bytes: Uint8Array;
  /** Absolute path, when `outDir` is set and the file was written there. */
  path?: string;
}

export interface OnFileContext {
  toolCallId: string;
  abortSignal?: AbortSignal;
}

/** What `onFile` may return: where the person or the app can find the file (a URL, a path, an id). */
export interface SavedFile {
  location?: string;
}

export interface OfficeToolsOptions {
  /**
   * Receives every made file (bytes included), e.g. to upload it or attach it
   * to the chat. Its `location` is shown to the model. Either this or `outDir`
   * is required.
   */
  // biome-ignore lint/suspicious/noConfusingVoidType: a callback that returns nothing must stay assignable
  onFile?: (file: OfficeFile, context: OnFileContext) => SavedFile | void | Promise<SavedFile | void>;
  /**
   * Folder to write made files to. Also the only folder the tools may read
   * when `readFile` is not given, and the only folder an edit with `inPlace`
   * may overwrite.
   */
  outDir?: string;
  /**
   * Reads a file by path for the tools that take one (read_text, preview_file,
   * extract_style, export_pdf, the edit tools, templates, images and
   * `rowsFrom`); return null when there is none.
   * You decide what a path means and which files the model may read.
   */
  readFile?: (path: string) => Uint8Array | null | undefined | Promise<Uint8Array | null | undefined>;
  /** BCP 47 tag used when a spec names none. Default "en-US". */
  locale?: string;
  /** Longest text `read_text` returns (1 000 to 1 000 000). Default 100 000. */
  maxReadChars?: number;
  /** `read_text` includes hidden content, marked as hidden. Default true. */
  markHidden?: boolean;
  /** "auto" fills formula results (LibreOffice, else IronCalc); "never" leaves them for Excel. Default "auto". */
  recalc?: "auto" | "never";
}

/** The result of a create tool, as the app sees it. The bytes go to `onFile`, never into the result. */
export type CreateToolOutput =
  | ({ ok: true; file: { kind: OutputKind; filename: string; mediaType: string; size: number; location?: string } } & Omit<Extract<CreateOutput, { ok: true }>, "ok" | "file">)
  | { ok: false; summary: string; today?: string; findings: Finding[]; omittedFindings: number };

export type { EditToolOutput, ExportPdfToolOutput, ExtractStyleOutput, PreviewToolOutput };

export type ReadToolOutput =
  | { ok: true; name: string; kind: ReadKind; text: string; truncated: boolean; hidden: string[]; hiddenIncluded: boolean }
  | { ok: false; name: string; error: string };

/** The guidance for the model: which tool to pick and how to write a good spec. Add it to your system prompt. */
export const officeSystemPrompt: string = officeGuide();

const readInput = z.object({
  path: z.string().min(1).max(4096).optional().describe("Path or id of the file, as the app gave it"),
  base64: z.string().min(1).optional().describe("The file content as base64, when there is no path"),
  kind: readKindInput,
  formulas: readFormulasInput,
  changes: readChangesInput,
});

/**
 * The eleven tools, keyed by name. Spread them into `tools`, or rename keys to
 * add a prefix. Inputs are typed loosely here because ai 6 and ai 7 infer a
 * zod schema's type differently (parsed versus raw input); the tools still
 * validate every call against the full schema.
 */
// biome-ignore lint/suspicious/noExplicitAny: see above, ai 6 and ai 7 infer different input types
type AnyInput = any;
export type OfficeTools = {
  create_workbook: Tool<AnyInput, CreateToolOutput>;
  create_deck: Tool<AnyInput, CreateToolOutput>;
  create_document: Tool<AnyInput, CreateToolOutput>;
  write_csv: Tool<AnyInput, CreateToolOutput>;
  read_text: Tool<AnyInput, ReadToolOutput>;
  preview_file: Tool<AnyInput, PreviewToolOutput>;
  extract_style: Tool<AnyInput, ExtractStyleOutput>;
  export_pdf: Tool<AnyInput, ExportPdfToolOutput>;
  edit_workbook: Tool<AnyInput, EditToolOutput>;
  edit_document: Tool<AnyInput, EditToolOutput>;
  edit_deck: Tool<AnyInput, EditToolOutput>;
};

const NO_PATHS = "This app lets the tools read no files by path; pass the content as base64 to read_text.";

/** The eleven Office tools, keyed by name: the four create tools, read_text, preview_file, extract_style, export_pdf and the three edit tools. */
export function officeTools(options: OfficeToolsOptions): OfficeTools {
  if (!options || (!options.onFile && !options.outDir)) throw new Error("officeTools needs onFile or outDir, so made files have somewhere to go.");
  const { onFile, readFile, locale = "en-US", maxReadChars = 100_000, markHidden = true, recalc = "auto" } = options;
  const outDir = options.outDir === undefined ? undefined : resolve(options.outDir);
  if (!Number.isInteger(maxReadChars) || maxReadChars < 1_000 || maxReadChars > 1_000_000) throw new Error("maxReadChars must be a whole number from 1000 to 1000000.");
  const folder = outDir ? folderHost({ outDir, cwd: outDir }) : undefined;
  const wording = onFile ? { ...GENERIC_WORDING, saved: "where the file was saved" } : GENERIC_WORDING;
  const describe = (name: ToolName) => toolDescription(name, wording);

  /** A host for one tool call: files go to outDir and to onFile; reads go to readFile, else to outDir. */
  const hostFor = (context: OnFileContext): ToolHost => ({
    read: async (path, maxBytes) => {
      if (readFile) {
        const bytes = await readFile(path);
        if (!bytes) return null;
        return bytes.length > maxBytes ? "too_large" : bytes;
      }
      if (!folder) throw new Error(NO_PATHS);
      return folder.read(path, maxBytes);
    },
    save: async (filename, bytes, kind) => {
      let location = folder ? await folder.save(filename, bytes, kind) : undefined;
      if (onFile) {
        const saved = await onFile({ kind, filename, mediaType: MEDIA_TYPES[kind], size: bytes.length, bytes, ...(location ? { path: location } : {}) }, context);
        if (saved?.location) location = saved.location;
      }
      return location ?? "";
    },
    ...(folder?.write ? { write: folder.write } : {}),
  });
  const ctx = ({ toolCallId, abortSignal }: OnFileContext) => hostFor({ toolCallId, abortSignal });

  const handOver = (result: CreateOutput): CreateToolOutput => {
    if (!result.ok) return result;
    const { file, ...rest } = result;
    const kind = file.filename.split(".").pop() as OutputKind;
    return { ...rest, ok: true, file: { kind, filename: file.filename, mediaType: file.mediaType, size: file.size, ...(file.path ? { location: file.path } : {}) } };
  };
  const text = (ok: boolean, value: string) => (ok ? { type: "text" as const, value } : { type: "error-text" as const, value });
  const createModelOutput = (output: CreateToolOutput) =>
    text(output.ok, createResultText(output.ok ? { ...output, file: { path: output.file.location ?? "", filename: output.file.filename, mediaType: output.file.mediaType, size: output.file.size } } : output));
  const createOptions = { locale, recalc };

  return {
    create_workbook: tool({
      description: describe("create_workbook"),
      inputSchema: zodSchema(createWorkbookInput),
      execute: async (input, o): Promise<CreateToolOutput> => handOver(await runCreateWorkbook(input, ctx(o), createOptions)),
      toModelOutput: ({ output }) => createModelOutput(output),
    }),
    create_deck: tool({
      description: describe("create_deck"),
      inputSchema: zodSchema(createDeckInput),
      execute: async (input, o): Promise<CreateToolOutput> => handOver(await runCreateDeck(input, ctx(o), createOptions)),
      toModelOutput: ({ output }) => createModelOutput(output),
    }),
    create_document: tool({
      description: describe("create_document"),
      inputSchema: zodSchema(createDocumentInput),
      execute: async (input, o): Promise<CreateToolOutput> => handOver(await runCreateDocument(input, ctx(o), createOptions)),
      toModelOutput: ({ output }) => createModelOutput(output),
    }),
    write_csv: tool({
      description: describe("write_csv"),
      inputSchema: zodSchema(writeCsvInput),
      execute: async (input, o): Promise<CreateToolOutput> => handOver(await runWriteCsv(input, ctx(o), { locale })),
      toModelOutput: ({ output }) => createModelOutput(output),
    }),
    read_text: tool({
      description: `${describe("read_text")} Give either the path of the file or its content as base64.`,
      inputSchema: zodSchema(readInput),
      execute: async ({ path, base64, kind, formulas, changes }, o): Promise<ReadToolOutput> => {
        if ((path === undefined) === (base64 === undefined)) return { ok: false, name: "the file", error: "Give either path or base64, not both and not neither." };
        const settings = { maxReadChars, markHidden, ...(formulas !== undefined ? { formulas } : {}), ...(changes ? { changes } : {}) };
        if (path !== undefined) {
          const out = await runReadFile({ path, kind }, ctx(o), settings);
          if (!out.ok) return { ok: false, name: path, error: out.error };
          const { path: name, ...rest } = out;
          return { name, ...rest };
        }
        const name = "the base64 content";
        const bytes = decodeBase64(base64!);
        if (bytes === "invalid") return { ok: false, name, error: "It is not valid base64." };
        if (bytes === "too_large") return { ok: false, name, error: `The file is larger than ${MAX_READ_BYTES / 1048576} MiB.` };
        const out = await runReadText(bytes, { kind, ...settings });
        return out.ok ? { name, ...out } : { ok: false, name, error: out.error };
      },
      toModelOutput: ({ output }) => text(output.ok, readResultText(output.name, output)),
    }),
    preview_file: tool({
      description: describe("preview_file"),
      inputSchema: zodSchema(previewFileInput),
      execute: async (input, o): Promise<PreviewToolOutput> => runPreviewFile(input, ctx(o)),
      toModelOutput: ({ output }) => {
        const value = previewResultText(output);
        if (!output.ok || !output.images.length) return text(output.ok, value);
        return { type: "content" as const, value: [{ type: "text" as const, text: value }, ...output.images.map((i) => ({ type: "file-data" as const, data: i.base64, mediaType: i.mediaType }))] };
      },
    }),
    extract_style: tool({
      description: describe("extract_style"),
      inputSchema: zodSchema(extractStyleInput),
      execute: async (input, o): Promise<ExtractStyleOutput> => runExtractStyle(input, ctx(o)),
      toModelOutput: ({ output }) => text(output.ok, extractStyleResultText(output)),
    }),
    export_pdf: tool({
      description: describe("export_pdf"),
      inputSchema: zodSchema(exportPdfInput),
      execute: async (input, o): Promise<ExportPdfToolOutput> => runExportPdf(input, ctx(o), { locale }),
      toModelOutput: ({ output }) => text(output.ok, exportPdfResultText(output)),
    }),
    edit_workbook: tool({
      description: describe("edit_workbook"),
      inputSchema: zodSchema(editWorkbookInput),
      execute: async (input, o): Promise<EditToolOutput> => runEditWorkbook(input, ctx(o)),
      toModelOutput: ({ output }) => text(output.ok, editResultText(output)),
    }),
    edit_document: tool({
      description: describe("edit_document"),
      inputSchema: zodSchema(editDocumentInput),
      execute: async (input, o): Promise<EditToolOutput> => runEditDocument(input, ctx(o)),
      toModelOutput: ({ output }) => text(output.ok, editResultText(output)),
    }),
    edit_deck: tool({
      description: describe("edit_deck"),
      inputSchema: zodSchema(editDeckInput),
      execute: async (input, o): Promise<EditToolOutput> => runEditDeck(input, ctx(o)),
      toModelOutput: ({ output }) => text(output.ok, editResultText(output)),
    }),
  };
}

// The MCP server: the eleven Office tools, the `office-files` prompt, the
// made files as resources and, for clients that show apps, a preview view.
// Transport-free; see stdio in cli.ts and HTTP in http.ts.

import { readdir } from "node:fs/promises";
import { join, resolve } from "node:path";

import { type CallToolResult, McpServer, PROTOCOL_VERSION_META_KEY, ResourceTemplate, type ServerContext, type Transport } from "@modelcontextprotocol/server";
import { serveStdio, type StdioServerHandle, StdioServerTransport } from "@modelcontextprotocol/server/stdio";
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
  folderHost,
  MAX_READ_BYTES,
  MEDIA_TYPES,
  officeGuide,
  officePlaybooks,
  type OutputKind,
  playbookMarkdown,
  previewFileInput,
  previewResultText,
  readFileCapped,
  readChangesInput,
  readFormulasInput,
  readKindInput,
  readResultText,
  resolveAllowedFile,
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
import { z } from "zod";

import { clientShowsApps, registerPreviewApp, withPreview } from "./app";
import { standardSchema } from "./schema";
import { VERSION } from "./version";

export interface OfficeMcpOptions {
  /** Folder the create tools write to. Default `./office-output` (from the working directory). */
  outDir?: string;
  /** Folders `read_text` may read from. Default: the working directory. The out folder is always allowed. */
  allowDirs?: string[];
  /** BCP 47 tag used when a spec names none. Default "en-US". */
  locale?: string;
  /** Longest text `read_text` returns. Default 100 000. */
  maxReadChars?: number;
  /** `read_text` includes hidden content, marked. Default true. */
  markHidden?: boolean;
  /** "auto" fills formula results (LibreOffice, else IronCalc); "never" leaves them for Excel. Default "auto". */
  recalc?: "auto" | "never";
  /** "auto" renders `preview_file` pages with LibreOffice on this machine when it is installed (level 2); "never" keeps previews to the file's own measures. Default "auto". */
  render?: "auto" | "never";
  /**
   * Also embed a made file in the tool result (an MCP embedded resource, base64)
   * when it is at most this many bytes. Default 0: never. At most 5 MiB.
   */
  embedMaxBytes?: number;
  /** Working directory that relative paths resolve against. Default `process.cwd()`. */
  cwd?: string;
}

/** Largest file the server embeds in a tool result, whatever `embedMaxBytes` says. */
export const EMBED_LIMIT_BYTES = 5 * 1024 * 1024;

/** First protocol version with the `resource_link` content type. */
const RESOURCE_LINK_SINCE = "2025-06-18";

/** Largest message the stdio transport reads; the same as the HTTP body limit, so `read_text` can take 50 MiB of base64. */
export const MAX_MESSAGE_BYTES = 64 * 1024 * 1024;

const schemas = {
  createWorkbook: standardSchema(createWorkbookInput),
  createDeck: standardSchema(createDeckInput),
  createDocument: standardSchema(createDocumentInput),
  writeCsv: standardSchema(writeCsvInput),
  previewFile: standardSchema(previewFileInput),
  extractStyle: standardSchema(extractStyleInput),
  exportPdf: standardSchema(exportPdfInput),
  editWorkbook: standardSchema(editWorkbookInput),
  editDocument: standardSchema(editDocumentInput),
  editDeck: standardSchema(editDeckInput),
  readText: standardSchema(
    z.object({
      path: z.string().min(1).max(4096).optional().describe("Path of the file; relative paths start at the server's working directory"),
      base64: z.string().min(1).optional().describe("The file content as base64, when there is no path"),
      kind: readKindInput,
      formulas: readFormulasInput,
      changes: readChangesInput,
    }),
  ),
};

/**
 * The protocol version of one request. A 2026-07-28 request names it in its
 * `_meta`; a 2025-era client agreed on it once, in `initialize`.
 */
function protocolVersion(server: McpServer, ctx: ServerContext): string {
  const named = (ctx.mcpReq.envelope as Record<string, unknown> | undefined)?.[PROTOCOL_VERSION_META_KEY];
  if (typeof named === "string") return named;
  // Deprecated for 2026-07-28 requests only; on a 2025-era connection it is the version from initialize.
  return server.server.getNegotiatedProtocolVersion() ?? "2024-11-05";
}

/** URI of a made file as an MCP resource. */
export const fileUri = (filename: string) => `office://output/${encodeURIComponent(filename)}`;

const INSTRUCTIONS =
  "Tools to create Excel, PowerPoint, Word and CSV files from a typed spec; to read .docx, .xlsx, .pptx and .csv files as text; to check a file's layout, read its style, export it to PDF and edit it in place of rebuilding it. " +
  "Created files are saved to a folder on this computer; each result gives the path, a summary and findings to fix. " +
  "The office-files prompt has the full guidance on which tool to pick and how to write a good spec. " +
  "Playbooks for common jobs (a financial model, a report, a contract redline, a pitch deck, editing a person's file) are prompts named office-playbook-<name> and resources at office://playbooks/<name>.";

/** Settings after defaults, with absolute folders. */
export interface ResolvedOptions {
  outDir: string;
  allowDirs: string[];
  locale: string;
  maxReadChars: number;
  markHidden: boolean;
  recalc: "auto" | "never";
  render: "auto" | "never";
  embedMaxBytes: number;
}

export function resolveOptions(options: OfficeMcpOptions = {}): ResolvedOptions {
  const cwd = options.cwd ?? process.cwd();
  const outDir = resolve(cwd, options.outDir ?? "office-output");
  const allowDirs = [...new Set([...(options.allowDirs?.length ? options.allowDirs : [cwd]).map((d) => resolve(cwd, d)), outDir])];
  const maxReadChars = options.maxReadChars ?? 100_000;
  if (!Number.isInteger(maxReadChars) || maxReadChars < 1_000 || maxReadChars > 1_000_000) throw new Error("maxReadChars must be a whole number from 1000 to 1000000.");
  const embedMaxBytes = options.embedMaxBytes ?? 0;
  if (!Number.isInteger(embedMaxBytes) || embedMaxBytes < 0 || embedMaxBytes > EMBED_LIMIT_BYTES) throw new Error(`embedMaxBytes must be a whole number from 0 to ${EMBED_LIMIT_BYTES}.`);
  const recalc = options.recalc ?? "auto";
  if (recalc !== "auto" && recalc !== "never") throw new Error('recalc must be "auto" or "never".');
  const render = options.render ?? "auto";
  if (render !== "auto" && render !== "never") throw new Error('render must be "auto" or "never".');
  return { outDir, allowDirs, locale: options.locale ?? "en-US", maxReadChars, markHidden: options.markHidden ?? true, recalc, render, embedMaxBytes };
}

/**
 * Makes an MCP server with the eleven tools, the `office-files` prompt, a
 * prompt and a resource per playbook, and a resource per made file. Use it as the factory of `serveStdio` or
 * `createMcpHandler` (`() => createOfficeServer(options)`) to serve both the
 * 2026-07-28 protocol and 2025-era clients.
 */
export function createOfficeServer(options: OfficeMcpOptions = {}): McpServer {
  const o = resolveOptions(options);
  const server = new McpServer({ name: "office", title: "Office files", version: VERSION }, { instructions: INSTRUCTIONS });

  /** A folder host per call that remembers what it saved, for the resource link and the embedded copy. */
  const callHost = () => {
    const saved: { filename: string; kind: OutputKind; bytes: Uint8Array }[] = [];
    const base = folderHost({ outDir: o.outDir, allowDirs: o.allowDirs, cwd: options.cwd, localRender: o.render === "auto" });
    const host: ToolHost = {
      ...base,
      save: async (filename, bytes, kind) => {
        saved.push({ filename, kind, bytes });
        return base.save(filename, bytes, kind);
      },
    };
    return { host, saved };
  };
  const fail = (text: string): CallToolResult => ({ isError: true, content: [{ type: "text", text }] });
  type Saved = ReturnType<typeof callHost>["saved"];
  const withFiles = (ctx: ServerContext, text: string, saved: Saved, at: (filename: string) => string): CallToolResult => {
    const content: CallToolResult["content"] = [{ type: "text", text }];
    const links = protocolVersion(server, ctx) >= RESOURCE_LINK_SINCE;
    for (const { filename, kind, bytes } of saved) {
      const mimeType = MEDIA_TYPES[kind];
      if (links) {
        content.push({ type: "resource_link", uri: fileUri(filename), name: filename, mimeType, size: bytes.length, description: `Saved at ${at(filename)}` });
      }
      if (bytes.length <= o.embedMaxBytes) content.push({ type: "resource", resource: { uri: fileUri(filename), mimeType, blob: Buffer.from(bytes).toString("base64") } });
    }
    return { content };
  };
  /** For a client that shows MCP Apps, the result also carries what the preview view needs. */
  const shown = async (ctx: ServerContext, result: CallToolResult, path: string | undefined, host: ToolHost): Promise<CallToolResult> =>
    path && clientShowsApps(server, ctx) ? withPreview(result, resolve(options.cwd ?? process.cwd(), path), host, fileUri) : result;
  const created = async (ctx: ServerContext, result: CreateOutput, { host, saved }: ReturnType<typeof callHost>): Promise<CallToolResult> =>
    result.ok ? shown(ctx, withFiles(ctx, createResultText(result), saved, () => result.file.path), result.file.path, host) : fail(createResultText(result));
  const edited = async (ctx: ServerContext, result: EditToolOutput, { host, saved }: ReturnType<typeof callHost>): Promise<CallToolResult> =>
    result.ok
      ? shown(ctx, withFiles(ctx, editResultText(result), saved, () => result.path ?? ""), result.dryRun ? undefined : result.path, host)
      : fail(editResultText(result));
  const writes = { readOnlyHint: false, destructiveHint: true, idempotentHint: true, openWorldHint: false };
  const reads = { readOnlyHint: true, openWorldHint: false };
  const describe = (name: ToolName) => toolDescription(name);
  const createOptions = { locale: o.locale, recalc: o.recalc };

  server.registerTool(
    "create_workbook",
    { title: "Create workbook", description: describe("create_workbook"), inputSchema: schemas.createWorkbook, annotations: writes },
    async (input, ctx) => {
      const call = callHost();
      return created(ctx, await runCreateWorkbook(input, call.host, createOptions), call);
    },
  );
  server.registerTool(
    "create_deck",
    { title: "Create deck", description: describe("create_deck"), inputSchema: schemas.createDeck, annotations: writes },
    async (input, ctx) => {
      const call = callHost();
      return created(ctx, await runCreateDeck(input, call.host, createOptions), call);
    },
  );
  server.registerTool(
    "create_document",
    { title: "Create document", description: describe("create_document"), inputSchema: schemas.createDocument, annotations: writes },
    async (input, ctx) => {
      const call = callHost();
      return created(ctx, await runCreateDocument(input, call.host, createOptions), call);
    },
  );
  server.registerTool(
    "write_csv",
    { title: "Write CSV", description: describe("write_csv"), inputSchema: schemas.writeCsv, annotations: writes },
    async (input, ctx) => {
      const call = callHost();
      return created(ctx, await runWriteCsv(input, call.host, { locale: o.locale }), call);
    },
  );
  server.registerTool(
    "preview_file",
    { title: "Preview file", description: describe("preview_file"), inputSchema: schemas.previewFile, annotations: reads },
    async (input): Promise<CallToolResult> => {
      const out = await runPreviewFile(input, callHost().host);
      if (!out.ok) return fail(previewResultText(out));
      return { content: [{ type: "text", text: previewResultText(out) }, ...out.images.map((i) => ({ type: "image" as const, data: i.base64, mimeType: i.mediaType }))] };
    },
  );
  server.registerTool(
    "extract_style",
    { title: "Read the style of a file", description: describe("extract_style"), inputSchema: schemas.extractStyle, annotations: reads },
    async (input): Promise<CallToolResult> => {
      const out = await runExtractStyle(input, callHost().host);
      return out.ok ? { content: [{ type: "text", text: extractStyleResultText(out) }] } : fail(extractStyleResultText(out));
    },
  );
  server.registerTool(
    "export_pdf",
    { title: "Export to PDF", description: describe("export_pdf"), inputSchema: schemas.exportPdf, annotations: writes },
    async (input, ctx): Promise<CallToolResult> => {
      const { host, saved } = callHost();
      const out: ExportPdfToolOutput = await runExportPdf(input, host, { locale: o.locale });
      return out.ok ? withFiles(ctx, exportPdfResultText(out), saved, () => out.file.path) : fail(exportPdfResultText(out));
    },
  );
  server.registerTool(
    "edit_workbook",
    { title: "Edit workbook", description: describe("edit_workbook"), inputSchema: schemas.editWorkbook, annotations: writes },
    async (input, ctx) => {
      const call = callHost();
      return edited(ctx, await runEditWorkbook(input, call.host), call);
    },
  );
  server.registerTool(
    "edit_document",
    { title: "Edit document", description: describe("edit_document"), inputSchema: schemas.editDocument, annotations: writes },
    async (input, ctx) => {
      const call = callHost();
      return edited(ctx, await runEditDocument(input, call.host), call);
    },
  );
  server.registerTool(
    "edit_deck",
    { title: "Edit deck", description: describe("edit_deck"), inputSchema: schemas.editDeck, annotations: writes },
    async (input, ctx) => {
      const call = callHost();
      return edited(ctx, await runEditDeck(input, call.host), call);
    },
  );

  server.registerTool(
    "read_text",
    {
      title: "Read file as text",
      description: `${toolDescription("read_text")} Give either a path (inside the folders this server may read: ${o.allowDirs.join(", ")}) or the file content as base64.`,
      inputSchema: schemas.readText,
      annotations: { readOnlyHint: true, openWorldHint: false },
    },
    async ({ path, base64, kind, formulas, changes }): Promise<CallToolResult> => {
      if ((path === undefined) === (base64 === undefined)) return fail("Give either path or base64, not both and not neither.");
      const settings = { maxReadChars: o.maxReadChars, markHidden: o.markHidden, ...(formulas !== undefined ? { formulas } : {}), ...(changes ? { changes } : {}) };
      if (path !== undefined) {
        const out = await runReadFile({ path, kind }, callHost().host, settings);
        if (!out.ok) return fail(`Could not read ${path}: ${out.error}`);
        return { content: [{ type: "text", text: readResultText(path, out) }] };
      }
      const bytes = decodeBase64(base64!);
      if (bytes === "too_large") return fail("Could not read the base64 content: the file is larger than 50 MiB.");
      if (bytes === "invalid") return fail("Could not read the base64 content: it is not valid base64.");
      const out = await runReadText(bytes, { kind, ...settings });
      const name = "the base64 content";
      return out.ok ? { content: [{ type: "text", text: readResultText(name, out) }] } : fail(readResultText(name, out));
    },
  );

  server.registerPrompt(
    "office-files",
    { title: "Office files guidance", description: "Which Office tool to pick and how to write a good workbook, deck, document or CSV spec." },
    () => ({ messages: [{ role: "user", content: { type: "text", text: officeGuide() } }] }),
  );

  // One prompt and one resource per playbook: the steps, checks and a complete example call for a common job.
  const playbooks = officePlaybooks();
  for (const playbook of playbooks) {
    server.registerPrompt(
      `office-playbook-${playbook.name}`,
      { title: playbook.title, description: playbook.when },
      () => ({ messages: [{ role: "user", content: { type: "text", text: playbookMarkdown(playbook, playbooks) } }] }),
    );
  }
  server.registerResource(
    "office-playbooks",
    new ResourceTemplate("office://playbooks/{name}", {
      list: async () => ({ resources: playbooks.map((p) => ({ uri: `office://playbooks/${p.name}`, name: p.title, description: p.when, mimeType: "text/markdown" })) }),
    }),
    { title: "Office playbooks", description: "Steps, checks and a complete example call for common Office jobs" },
    async (uri, { name }) => {
      const playbook = playbooks.find((p) => p.name === String(name));
      if (!playbook) throw new Error(`No playbook named ${String(name)}; the playbooks are: ${playbooks.map((p) => p.name).join(", ")}.`);
      return { contents: [{ uri: uri.href, mimeType: "text/markdown", text: playbookMarkdown(playbook, playbooks) }] };
    },
  );

  server.registerResource(
    "office-output",
    new ResourceTemplate("office://output/{filename}", {
      list: async () => {
        const names = await readdir(o.outDir).catch(() => [] as string[]);
        const resources = [];
        for (const name of names) {
          const kind = name.split(".").pop() as keyof typeof MEDIA_TYPES;
          if (name.startsWith(".") || !(kind in MEDIA_TYPES)) continue;
          resources.push({ uri: fileUri(name), name, mimeType: MEDIA_TYPES[kind] });
        }
        return { resources };
      },
    }),
    { title: "Made Office files", description: `Files the create tools saved in ${o.outDir}` },
    async (uri, { filename }) => {
      const name = decodeURIComponent(String(filename));
      const path = await resolveAllowedFile(join(o.outDir, name), [o.outDir]);
      const kind = name.split(".").pop() as keyof typeof MEDIA_TYPES;
      const bytes = await readFileCapped(path, MAX_READ_BYTES);
      if (bytes === "too_large") throw new Error(`The file is larger than ${MAX_READ_BYTES / 1048576} MiB.`);
      return { contents: [{ uri: uri.href, mimeType: MEDIA_TYPES[kind] ?? "application/octet-stream", blob: Buffer.from(bytes).toString("base64") }] };
    },
  );

  registerPreviewApp(server);
  return server;
}

/**
 * Connects the server to one transport. A connection made this way speaks the
 * 2025-era protocol (the `initialize` handshake) only; `startStdioServer`
 * and `startHttpServer` serve 2026-07-28 too. Kept for embedding with a
 * transport of your own.
 */
export async function connectOfficeServer(server: McpServer, transport: Transport): Promise<void> {
  await server.connect(transport);
}

/**
 * Serves the tools over stdio (this process's stdin and stdout), to clients of
 * protocol 2026-07-28 (`server/discover`) and of the 2025-era versions
 * (`initialize`). Returns a handle whose `close()` ends the connection.
 */
export async function startStdioServer(options: OfficeMcpOptions = {}): Promise<StdioServerHandle> {
  resolveOptions(options); // fail now on bad options, not at the first message
  return serveStdio(() => createOfficeServer(options), {
    transport: new StdioServerTransport(process.stdin, process.stdout, { maxBufferSize: MAX_MESSAGE_BYTES }),
    onerror: (error) => process.stderr.write(`office-mcp: ${error.message}\n`),
  });
}

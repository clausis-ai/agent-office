// MCP Apps: a preview of a made file inside the chat, for clients that show
// apps (the io.modelcontextprotocol/ui extension). A client that does not
// declare the extension gets the tools, resources and results it got before,
// unchanged. The view is one HTML file, preview.html, with no build step.

import { readFile, stat } from "node:fs/promises";
import { basename } from "node:path";

import {
  type CallToolResult,
  CLIENT_CAPABILITIES_META_KEY,
  type ClientCapabilities,
  type ListResourcesResult,
  type ListToolsResult,
  type McpServer,
  type ServerContext,
} from "@modelcontextprotocol/server";
import { MEDIA_TYPES, type PreviewToolOutput, runPreviewFile, type ToolHost } from "@vatsonai/office-tools";

/** The extension a client declares, with its mime types, when it shows apps. */
export const UI_EXTENSION_ID = "io.modelcontextprotocol/ui";
/** The mime type of an MCP Apps view. */
export const APP_MIME_TYPE = "text/html;profile=mcp-app";
/** The one view: a strip of page images with the file's name and size. */
export const PREVIEW_URI = "ui://office/preview.html";
/** Key in a tool result's `_meta` that carries the page images. `_meta` is not for the model. */
export const PREVIEW_IMAGES_META_KEY = "office/previews";
/** Caps on the images in one tool result: a few small pages, so the result stays small. */
export const PREVIEW_LIMITS = { maxImages: 3, imageWidth: 800, maxImageBytes: 300_000 } as const;
/** Tools whose result the view shows. */
export const PREVIEW_TOOLS = ["create_workbook", "create_deck", "create_document", "edit_workbook", "edit_document", "edit_deck"] as const;

const MAX_OUTLINE_LINES = 20;
const MAX_OUTLINE_CHARS = 200;
const UNIT = { pptx: "slide", xlsx: "sheet", docx: "page" } as const;

/**
 * True when the client of this request shows MCP Apps views of our mime type.
 * A 2026-07-28 request names the client's capabilities itself; a 2025-era
 * client declared them once, in `initialize`.
 */
export function clientShowsApps(server: McpServer, ctx: ServerContext): boolean {
  const envelope = ctx.mcpReq.envelope as Record<string, unknown> | undefined;
  const caps = (envelope ? envelope[CLIENT_CAPABILITIES_META_KEY] : server.server.getClientCapabilities()) as ClientCapabilities | undefined;
  const ui = caps?.extensions?.[UI_EXTENSION_ID] as { mimeTypes?: unknown } | undefined;
  return Array.isArray(ui?.mimeTypes) && ui.mimeTypes.includes(APP_MIME_TYPE);
}

let html: Promise<string> | undefined;
/** The view, read once. It sits next to this module: in src for tests, in dist when packed. */
const previewHtml = () => (html ??= readFile(new URL("./preview.html", import.meta.url), "utf8"));

type Handler = (request: unknown, ctx: ServerContext) => Promise<unknown>;

/**
 * Replaces the SDK's handler for a list method with one that changes its
 * result for this request. The SDK has no public hook for this; the tests
 * check that the change still takes.
 */
function changeList<R>(server: McpServer, method: "tools/list" | "resources/list", change: (result: R, ctx: ServerContext) => R): void {
  const protocol = server.server as unknown as { _getRequestHandler(method: string): Handler | undefined };
  const original = protocol._getRequestHandler(method);
  if (!original) throw new Error(`No ${method} handler to extend.`);
  server.server.removeRequestHandler(method);
  server.server.setRequestHandler(method, (async (request: unknown, ctx: ServerContext) => change((await original(request, ctx)) as R, ctx)) as never);
}

/**
 * Registers the view and points the create and edit tools at it, for clients
 * that show apps only. Call it after the tools and resources are registered.
 */
export function registerPreviewApp(server: McpServer): void {
  server.registerResource(
    "office-preview",
    PREVIEW_URI,
    { title: "Office file preview", description: "Shows the pages of a made file in the chat.", mimeType: APP_MIME_TYPE },
    async (uri) => ({ contents: [{ uri: uri.href, mimeType: APP_MIME_TYPE, text: await previewHtml(), _meta: { ui: { prefersBorder: true } } }] }),
  );
  const shown = new Set<string>(PREVIEW_TOOLS);
  const ui = { ui: { resourceUri: PREVIEW_URI }, "ui/resourceUri": PREVIEW_URI };
  changeList<ListToolsResult>(server, "tools/list", (result, ctx) =>
    clientShowsApps(server, ctx) ? { ...result, tools: result.tools.map((t) => (shown.has(t.name) ? { ...t, _meta: { ...t._meta, ...ui } } : t)) } : result,
  );
  changeList<ListResourcesResult>(server, "resources/list", (result, ctx) =>
    clientShowsApps(server, ctx) ? result : { ...result, resources: result.resources.filter((r) => r.uri !== PREVIEW_URI) },
  );
}

/** What the view needs, beside the text the model reads. */
export interface PreviewContent {
  file: { name: string; path: string; uri: string; kind: "xlsx" | "pptx" | "docx"; mimeType: string; size: number };
  preview?: {
    /** Slides, sheets or pages in the file. */
    count: number;
    unit: "slide" | "sheet" | "page";
    /** 1: outline only; 1.5: drawn without LibreOffice; 2: rendered by LibreOffice. */
    level: 1 | 1.5 | 2;
    /** The first lines of the outline, content of the file. */
    outline: string[];
    /** The pages whose images are in `_meta`, in order. */
    pages: { page: number; width: number; height: number }[];
  };
}

/**
 * Adds the view's data to a tool result that made a file: `structuredContent`
 * with the file and its outline, and the first page images in `_meta`.
 * A preview that fails leaves the images out, not the result.
 */
export async function withPreview(result: CallToolResult, path: string, host: ToolHost, uri: (filename: string) => string): Promise<CallToolResult> {
  const name = basename(path);
  const kind = name.split(".").pop()?.toLowerCase();
  if (kind !== "xlsx" && kind !== "pptx" && kind !== "docx") return result;
  const size = await stat(path).then((s) => s.size, () => 0);
  const content: PreviewContent = { file: { name, path, uri: uri(name), kind, mimeType: MEDIA_TYPES[kind], size } };
  let out: PreviewToolOutput | undefined;
  try {
    out = await runPreviewFile({ path, images: true, pages: `1-${PREVIEW_LIMITS.maxImages}` }, host, PREVIEW_LIMITS);
  } catch {
    out = undefined;
  }
  const images = out?.ok ? capImages(out.images) : [];
  if (out?.ok) {
    content.preview = {
      count: out.count,
      unit: UNIT[out.kind],
      level: out.level,
      outline: out.outline.slice(0, MAX_OUTLINE_LINES).map((l) => (l.length > MAX_OUTLINE_CHARS ? `${l.slice(0, MAX_OUTLINE_CHARS - 3)}...` : l)),
      pages: images.map(({ page, width, height }) => ({ page, width, height })),
    };
  }
  return {
    ...result,
    structuredContent: content as unknown as Record<string, unknown>,
    _meta: { ...result._meta, [PREVIEW_IMAGES_META_KEY]: images.map(({ page, width, height, base64 }) => ({ page, width, height, mimeType: "image/png", data: base64 })) },
  };
}

/** The renderer keeps to the limits; this holds them whatever it does. */
function capImages<T extends { base64: string }>(images: T[]): T[] {
  const kept: T[] = [];
  let bytes = 0;
  for (const image of images.slice(0, PREVIEW_LIMITS.maxImages)) {
    bytes += Math.floor((image.base64.length * 3) / 4);
    if (bytes > PREVIEW_LIMITS.maxImageBytes) break;
    kept.push(image);
  }
  return kept;
}

import { mkdtempSync, realpathSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";

import { type CallToolResult, Client, type ClientCapabilities, InMemoryTransport, StreamableHTTPClientTransport } from "@modelcontextprotocol/client";
import { EXTENSION_ID, getUiCapability, RESOURCE_MIME_TYPE, RESOURCE_URI_META_KEY } from "@modelcontextprotocol/ext-apps/server";
import { serveStdio } from "@modelcontextprotocol/server/stdio";
import { EXAMPLE_DECK_SPEC, EXAMPLE_DOCUMENT_SPEC, EXAMPLE_WORKBOOK_SPEC } from "@vatsonai/office-spec";
import { afterEach, beforeEach, describe, expect, it } from "vitest";

import { APP_MIME_TYPE, PREVIEW_IMAGES_META_KEY, PREVIEW_LIMITS, PREVIEW_TOOLS, PREVIEW_URI, UI_EXTENSION_ID } from "../src/app";
import { startHttpServer } from "../src/http";
import { createOfficeServer } from "../src/server";

let dir: string;
let out: string;
const clients: Client[] = [];

/** The MCP Apps capability as Claude, ChatGPT, VS Code and other hosts declare it. */
const APPS: ClientCapabilities = { extensions: { [EXTENSION_ID]: { mimeTypes: [RESOURCE_MIME_TYPE] } } };

/** A client over an in-memory pipe to the server as the stdio command serves it. */
async function connect(capabilities: ClientCapabilities, era: "modern" | "legacy" = "modern"): Promise<Client> {
  const [a, b] = InMemoryTransport.createLinkedPair();
  serveStdio(() => createOfficeServer({ outDir: out, cwd: dir, recalc: "never" }), { transport: a });
  const c = new Client({ name: "test", version: "0.0.0" }, { capabilities, ...(era === "modern" ? { versionNegotiation: { mode: { pin: "2026-07-28" } } } : {}) });
  await c.connect(b);
  clients.push(c);
  return c;
}

const call = async (c: Client, name: string, args: Record<string, unknown>) => (await c.callTool({ name, arguments: args })) as CallToolResult;
type Image = { page: number; width: number; height: number; mimeType: string; data: string };
const imagesOf = (r: CallToolResult) => (r._meta?.[PREVIEW_IMAGES_META_KEY] ?? []) as Image[];

beforeEach(() => {
  dir = mkdtempSync(join(tmpdir(), "office-mcp-app-"));
  out = join(dir, "out");
});
afterEach(async () => {
  await Promise.all(clients.splice(0).map((c) => c.close()));
});

describe("MCP Apps preview", () => {
  it("uses the names and mime type of the MCP Apps extension", () => {
    expect(UI_EXTENSION_ID).toBe(EXTENSION_ID);
    expect(APP_MIME_TYPE).toBe(RESOURCE_MIME_TYPE);
    expect(getUiCapability(APPS)?.mimeTypes).toContain(APP_MIME_TYPE);
  });

  for (const era of ["modern", "legacy"] as const) {
    it(`points the create and edit tools at the view for a ${era} client that shows apps`, async () => {
      const c = await connect(APPS, era);
      const { tools } = await c.listTools();
      for (const t of tools) {
        if ((PREVIEW_TOOLS as readonly string[]).includes(t.name)) {
          expect(t._meta, t.name).toMatchObject({ ui: { resourceUri: PREVIEW_URI }, [RESOURCE_URI_META_KEY]: PREVIEW_URI });
        } else expect(t._meta, t.name).toBeUndefined();
      }
      const { resources } = await c.listResources();
      expect(resources).toContainEqual(expect.objectContaining({ uri: PREVIEW_URI, mimeType: APP_MIME_TYPE }));
    });
  }

  it("serves the view as one self-contained HTML file with the MCP Apps mime type", async () => {
    const c = await connect(APPS);
    const { contents } = await c.readResource({ uri: PREVIEW_URI });
    expect(contents).toHaveLength(1);
    const view = contents[0] as { uri: string; mimeType: string; text: string };
    expect(view.uri).toBe(PREVIEW_URI);
    expect(view.mimeType).toBe(RESOURCE_MIME_TYPE);
    expect(view.text).toMatch(/^<!doctype html>/i);
    expect(view.text).toContain('"ui/initialize"');
    // No request leaves the frame: no remote scripts, styles, images or fetches.
    expect(view.text).not.toMatch(/\b(src|href)\s*=\s*["']?(https?:)?\/\//i);
    expect(view.text).not.toMatch(/@import|\bfetch\(|XMLHttpRequest|WebSocket/);
  });

  it("adds the file, its outline and the first page images to a create result", async () => {
    const c = await connect(APPS);
    for (const [tool, spec, kind, unit] of [
      ["create_workbook", EXAMPLE_WORKBOOK_SPEC, "xlsx", "sheet"],
      ["create_deck", EXAMPLE_DECK_SPEC, "pptx", "slide"],
      ["create_document", EXAMPLE_DOCUMENT_SPEC, "docx", "page"],
    ] as const) {
      const r = await call(c, tool, { filename: `preview-${kind}`, spec });
      expect(r.isError, tool).toBeFalsy();
      const name = `preview-${kind}.${kind}`;
      expect(r.content.map((x) => x.type)).toEqual(["text", "resource_link"]);
      expect(r.structuredContent).toMatchObject({
        file: { name, path: join(realpathSync(out), name), uri: `office://output/${name}`, kind, size: expect.any(Number) },
        preview: { unit, count: expect.any(Number), outline: expect.any(Array) },
      });
      const images = imagesOf(r);
      expect(images.length, tool).toBeGreaterThan(0);
      expect((r.structuredContent as { preview: { pages: unknown[] } }).preview.pages).toEqual(images.map(({ page, width, height }) => ({ page, width, height })));
      for (const image of images) {
        expect(image.mimeType).toBe("image/png");
        expect(Buffer.from(image.data, "base64").subarray(1, 4).toString()).toBe("PNG");
      }
    }
  });

  it("keeps the images within the caps", async () => {
    const c = await connect(APPS);
    const r = await call(c, "create_deck", { spec: EXAMPLE_DECK_SPEC });
    const images = imagesOf(r);
    expect(EXAMPLE_DECK_SPEC.slides.length).toBeGreaterThan(PREVIEW_LIMITS.maxImages);
    expect(images.map((i) => i.page)).toEqual([1, 2, 3]);
    expect(images.reduce((a, i) => a + Buffer.from(i.data, "base64").length, 0)).toBeLessThanOrEqual(PREVIEW_LIMITS.maxImageBytes);
    for (const i of images) expect(i.width).toBeLessThanOrEqual(PREVIEW_LIMITS.imageWidth);
    const outline = (r.structuredContent as { preview: { outline: string[] } }).preview.outline;
    expect(outline.length).toBeLessThanOrEqual(20);
    // The whole result, images included, stays small.
    expect(JSON.stringify(r).length).toBeLessThan(500_000);
  });

  it("previews an edited copy, but not a dry run, and leaves write_csv as it was", async () => {
    const c = await connect(APPS);
    await call(c, "create_document", { filename: "memo", spec: EXAMPLE_DOCUMENT_SPEC });
    const heading = (EXAMPLE_DOCUMENT_SPEC.blocks.find((b) => b.kind === "heading") as { text: string }).text;
    const plan = { ops: [{ op: "replace_text", find: heading, replace: "Changed" }] };
    const edit = await call(c, "edit_document", { path: join(out, "memo.docx"), filename: "memo-2", plan });
    expect(edit.structuredContent).toMatchObject({ file: { name: "memo-2.docx" } });
    expect(imagesOf(edit).length).toBeGreaterThan(0);
    const dry = await call(c, "edit_document", { path: join(out, "memo.docx"), dryRun: true, plan });
    expect(dry.structuredContent).toBeUndefined();
    const csv = await call(c, "write_csv", { rows: [["a"]] });
    expect(csv.structuredContent).toBeUndefined();
    expect(csv._meta?.[PREVIEW_IMAGES_META_KEY]).toBeUndefined();
  });

  for (const [label, capabilities] of [
    ["no extensions", {}],
    ["the extension without our mime type", { extensions: { [EXTENSION_ID]: { mimeTypes: ["text/html"] } } }],
  ] as const) {
    it(`gives a client with ${label} the tools, resources and results it got before`, async () => {
      for (const era of ["modern", "legacy"] as const) {
        const c = await connect(capabilities as ClientCapabilities, era);
        const { tools } = await c.listTools();
        for (const t of tools) expect(t._meta, t.name).toBeUndefined();
        // The list differs from an app client's in the view's _meta only.
        const apps = await connect(APPS, era);
        const strip = (list: { _meta?: unknown }[]) => list.map(({ _meta, ...t }) => t);
        expect(JSON.stringify(tools)).toBe(JSON.stringify(strip((await apps.listTools()).tools)));
        const r = await call(c, "create_deck", { filename: `plain-${era}`, spec: EXAMPLE_DECK_SPEC });
        expect(r.structuredContent).toBeUndefined();
        // Only the SDK's own keys (the server's name on a 2026-07-28 response).
        for (const key of Object.keys(r._meta ?? {})) expect(key).toMatch(/^io\.modelcontextprotocol\//);
        expect(r.content.map((x) => x.type)).toEqual(["text", "resource_link"]);
        const { resources } = await c.listResources();
        expect(resources.map((x) => x.uri)).not.toContain(PREVIEW_URI);
      }
    });
  }

  it("works over Streamable HTTP for both protocol eras", async () => {
    const { url, close } = await startHttpServer({ port: 0, outDir: out, recalc: "never" });
    try {
      for (const era of ["modern", "legacy"] as const) {
        const c = new Client({ name: "t", version: "1" }, { capabilities: APPS, ...(era === "modern" ? { versionNegotiation: { mode: { pin: "2026-07-28" } } } : {}) });
        await c.connect(new StreamableHTTPClientTransport(new URL(url)));
        clients.push(c);
        expect(c.getProtocolEra()).toBe(era);
        const deck = (await c.listTools()).tools.find((t) => t.name === "create_deck");
        expect(deck?._meta).toMatchObject({ ui: { resourceUri: PREVIEW_URI } });
        const r = await call(c, "create_deck", { filename: `http-${era}`, spec: EXAMPLE_DECK_SPEC });
        expect(r.structuredContent).toMatchObject({ file: { name: `http-${era}.pptx` } });
        expect(imagesOf(r).length).toBeGreaterThan(0);
      }
    } finally {
      await Promise.all(clients.splice(0).map((c) => c.close()));
      await close();
    }
  });
});

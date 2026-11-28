import { existsSync, mkdtempSync, readFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";

import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { StdioClientTransport } from "@modelcontextprotocol/sdk/client/stdio.js";
import { StreamableHTTPClientTransport } from "@modelcontextprotocol/sdk/client/streamableHttp.js";
import type { CallToolResult } from "@modelcontextprotocol/sdk/types.js";
import { describe, expect, it } from "vitest";

import { isLoopback, startHttpServer } from "../src/http";

const cli = fileURLToPath(new URL("../dist/cli.js", import.meta.url));
const initialize = { jsonrpc: "2.0", id: 1, method: "initialize", params: { protocolVersion: "2025-11-25", capabilities: {}, clientInfo: { name: "t", version: "1" } } };
const post = (url: string, headers: Record<string, string> = {}) =>
  fetch(url, { method: "POST", headers: { "content-type": "application/json", accept: "application/json, text/event-stream", ...headers }, body: JSON.stringify(initialize) });

describe("Streamable HTTP", () => {
  it("serves the tools on 127.0.0.1 with a bearer token, and rejects a wrong token, a foreign Host and a foreign Origin", async () => {
    const out = mkdtempSync(join(tmpdir(), "office-mcp-http-"));
    const { url, close } = await startHttpServer({ port: 0, token: "test-token-123", outDir: out, recalc: "never" });
    try {
      expect(url).toMatch(/^http:\/\/127\.0\.0\.1:\d+\/mcp$/);
      expect((await post(url)).status).toBe(401);
      expect((await post(url, { authorization: "Bearer wrong" })).status).toBe(401);
      expect((await post(url, { authorization: "Bearer test-token-123", origin: "http://evil.example" })).status).toBe(403);
      expect((await post(url.replace("/mcp", "/other"), { authorization: "Bearer test-token-123" })).status).toBe(404);

      const client = new Client({ name: "t", version: "1" });
      await client.connect(new StreamableHTTPClientTransport(new URL(url), { requestInit: { headers: { authorization: "Bearer test-token-123" } } }));
      const r = (await client.callTool({ name: "write_csv", arguments: { filename: "over http", rows: [["a", 1]] } })) as CallToolResult;
      expect((r.content[0] as { text: string }).text).toContain("Created over-http.csv");
      expect(readFileSync(join(out, "over-http.csv"), "utf8")).toBe("a,1\r\n");
      await client.close();
    } finally {
      await close();
    }
  });

  it("refuses a Host header that is not the loopback address it listens on", async () => {
    const { url, close } = await startHttpServer({ port: 0 });
    try {
      const { request } = await import("node:http");
      const status = await new Promise<number>((done, fail) => {
        const u = new URL(url);
        const req = request({ host: u.hostname, port: u.port, path: u.pathname, method: "POST", headers: { host: "attacker.example", "content-type": "application/json" } }, (res) => {
          res.resume();
          done(res.statusCode ?? 0);
        });
        req.on("error", fail);
        req.end(JSON.stringify(initialize));
      });
      expect(status).toBe(403);
    } finally {
      await close();
    }
  });

  it("will not listen on a non-loopback address without a token", async () => {
    expect(isLoopback("127.0.0.1")).toBe(true);
    expect(isLoopback("0.0.0.0")).toBe(false);
    await expect(startHttpServer({ host: "0.0.0.0", port: 0 })).rejects.toThrow(/needs a bearer token/);
  });
});

describe.skipIf(!existsSync(cli))("stdio bin (built)", () => {
  it("runs as a child process and makes a file through the SDK client", async () => {
    const out = mkdtempSync(join(tmpdir(), "office-mcp-stdio-"));
    const client = new Client({ name: "t", version: "1" });
    await client.connect(new StdioClientTransport({ command: process.execPath, args: [cli, "--out", out, "--recalc", "never"], stderr: "pipe" }));
    const { tools } = await client.listTools();
    expect(tools).toHaveLength(11);
    const r = (await client.callTool({ name: "create_deck", arguments: { spec: { title: "Smoke", slides: [{ kind: "title", title: "Smoke" }] } } })) as CallToolResult;
    expect(r.isError).toBeFalsy();
    expect(existsSync(join(out, "Smoke.pptx"))).toBe(true);
    await client.close();
  });
});

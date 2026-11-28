import { spawn } from "node:child_process";
import { existsSync, mkdtempSync, readFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { createInterface } from "node:readline";
import { fileURLToPath } from "node:url";

import { type CallToolResult, Client, StreamableHTTPClientTransport } from "@modelcontextprotocol/client";
import { StdioClientTransport } from "@modelcontextprotocol/client/stdio";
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

      const http = () => new StreamableHTTPClientTransport(new URL(url), { requestInit: { headers: { authorization: "Bearer test-token-123" } } });
      const client = new Client({ name: "t", version: "1" }, { versionNegotiation: { mode: { pin: "2026-07-28" } } });
      await client.connect(http());
      expect(client.getProtocolEra()).toBe("modern");
      const r = (await client.callTool({ name: "write_csv", arguments: { filename: "over http", rows: [["a", 1]] } })) as CallToolResult;
      expect((r.content[0] as { text: string }).text).toContain("Created over-http.csv");
      expect(r.content[1]).toMatchObject({ type: "resource_link", uri: "office://output/over-http.csv" });
      expect(readFileSync(join(out, "over-http.csv"), "utf8")).toBe("a,1\r\n");
      await client.close();

      // A 2025-era client: initialize, then one session.
      const legacy = new Client({ name: "t", version: "1" });
      await legacy.connect(http());
      expect(legacy.getProtocolEra()).toBe("legacy");
      expect(legacy.getNegotiatedProtocolVersion()).toBe("2025-11-25");
      expect((await legacy.listTools()).tools).toHaveLength(11);
      await legacy.close();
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

  it("answers a raw 2025-era initialize with a session id", async () => {
    const { url, close } = await startHttpServer({ port: 0 });
    try {
      const res = await post(url);
      expect(res.status).toBe(200);
      expect(res.headers.get("mcp-session-id")).toMatch(/^[0-9a-f-]{36}$/);
      expect(await res.text()).toContain('"protocolVersion":"2025-11-25"');
    } finally {
      await close();
    }
  });
});

/** Talks newline-delimited JSON-RPC to the built command, as a 2025-era client does. */
function rawStdio(out: string) {
  const child = spawn(process.execPath, [cli, "--out", out, "--recalc", "never"], { stdio: ["pipe", "pipe", "pipe"] });
  const waiting = new Map<number, { done: (reply: Record<string, unknown>) => void; fail: (error: Error) => void }>();
  createInterface({ input: child.stdout }).on("line", (line) => {
    const reply = JSON.parse(line) as { id?: number };
    if (typeof reply.id === "number") waiting.get(reply.id)?.done(reply);
  });
  child.once("exit", (code) => waiting.forEach((w) => w.fail(new Error(`server exited with ${code}`))));
  let next = 1;
  return {
    request: (method: string, params: unknown) =>
      new Promise<Record<string, unknown>>((done, fail) => {
        const id = next++;
        waiting.set(id, { done, fail });
        child.stdin.write(`${JSON.stringify({ jsonrpc: "2.0", id, method, params })}\n`);
      }),
    notify: (method: string) => child.stdin.write(`${JSON.stringify({ jsonrpc: "2.0", method })}\n`),
    close: () => new Promise((done) => (child.once("exit", done), child.stdin.end())),
  };
}

describe.skipIf(!existsSync(cli))("stdio bin (built)", () => {
  it("serves a 2026-07-28 client (server/discover, no initialize) and makes a file", async () => {
    const out = mkdtempSync(join(tmpdir(), "office-mcp-stdio-"));
    const client = new Client({ name: "t", version: "1" }, { versionNegotiation: { mode: { pin: "2026-07-28" } } });
    await client.connect(new StdioClientTransport({ command: process.execPath, args: [cli, "--out", out, "--recalc", "never"], stderr: "pipe" }));
    expect(client.getProtocolEra()).toBe("modern");
    expect(client.getNegotiatedProtocolVersion()).toBe("2026-07-28");
    const { tools } = await client.listTools();
    expect(tools).toHaveLength(11);
    const r = (await client.callTool({ name: "create_deck", arguments: { spec: { title: "Smoke", slides: [{ kind: "title", title: "Smoke" }] } } })) as CallToolResult;
    expect(r.isError).toBeFalsy();
    expect(existsSync(join(out, "Smoke.pptx"))).toBe(true);
    await client.close();
  });
});

describe.skipIf(!existsSync(cli))("stdio bin (built), 2025-era handshake", () => {
  it.each(["2025-06-18", "2025-11-25"])("answers a raw initialize on %s and serves the tools", async (version) => {
    const out = mkdtempSync(join(tmpdir(), "office-mcp-legacy-"));
    const server = rawStdio(out);
    try {
      const init = await server.request("initialize", { protocolVersion: version, capabilities: {}, clientInfo: { name: "old", version: "1" } });
      expect(init).toMatchObject({ result: { protocolVersion: version, serverInfo: { name: "office" }, capabilities: { tools: {} } } });
      expect((init.result as { instructions: string }).instructions).toContain("office-files prompt");
      server.notify("notifications/initialized");
      const list = await server.request("tools/list", {});
      expect((list.result as { tools: unknown[] }).tools).toHaveLength(11);
      const csv = await server.request("tools/call", { name: "write_csv", arguments: { rows: [["a", 1]] } });
      const content = (csv.result as CallToolResult).content;
      expect(content.map((c) => c.type)).toEqual(["text", "resource_link"]);
      expect(readFileSync(join(out, "data.csv"), "utf8")).toBe("a,1\r\n");
      // A message over the SDK's 10 MB stdio default still arrives (read_text takes up to 50 MiB of base64).
      const big = await server.request("tools/call", { name: "read_text", arguments: { base64: "UEsDB".padEnd(12 * 1024 * 1024, "A") } });
      expect((big.result as CallToolResult).isError).toBe(true);
    } finally {
      await server.close();
    }
  });
});

// Streamable HTTP transport, opt in. Binds 127.0.0.1 by default, checks the
// Host header against the address it listens on (DNS rebinding) and an
// optional bearer token. Protocol 2026-07-28 requests are stateless: each one
// is served by a fresh server. Clients of the 2025-era versions start with
// `initialize` and keep one session each (`Mcp-Session-Id`).

import { createHash, randomUUID, timingSafeEqual } from "node:crypto";
import { createServer, type IncomingMessage, type Server, type ServerResponse } from "node:http";
import type { AddressInfo } from "node:net";

import { NodeStreamableHTTPServerTransport, toNodeHandler, toWebRequest } from "@modelcontextprotocol/node";
import { createMcpHandler, isInitializeRequest, isLegacyRequest } from "@modelcontextprotocol/server";

import { connectOfficeServer, createOfficeServer, type OfficeMcpOptions } from "./server";

export interface HttpOptions extends OfficeMcpOptions {
  /** Address to listen on. Default "127.0.0.1". */
  host?: string;
  /** Port. Default 8765; 0 picks a free one. */
  port?: number;
  /**
   * Bearer token clients must send (`Authorization: Bearer <token>`). Required
   * when `host` is not a loopback address.
   */
  token?: string;
  /** Path the MCP endpoint is served on. Default "/mcp". */
  path?: string;
}

/** Most open sessions of 2025-era clients at once. */
export const MAX_SESSIONS = 64;

/** Largest request body, in bytes. */
export const MAX_BODY_BYTES = 64 * 1024 * 1024;

const LOOPBACK = new Set(["127.0.0.1", "::1", "localhost"]);

export function isLoopback(host: string): boolean {
  return LOOPBACK.has(host) || /^127\.\d+\.\d+\.\d+$/.test(host);
}

const digest = (s: string) => createHash("sha256").update(s).digest();

function send(res: ServerResponse, status: number, message: string, headers: Record<string, string> = {}): void {
  res.writeHead(status, { "content-type": "application/json", ...headers });
  res.end(JSON.stringify({ jsonrpc: "2.0", error: { code: -32000, message }, id: null }));
}

async function readBody(req: IncomingMessage): Promise<unknown> {
  const chunks: Buffer[] = [];
  let size = 0;
  for await (const chunk of req) {
    size += (chunk as Buffer).length;
    if (size > MAX_BODY_BYTES) throw new Error("too_large");
    chunks.push(chunk as Buffer);
  }
  return JSON.parse(Buffer.concat(chunks).toString("utf8"));
}

/** Starts the HTTP server. Resolves once it listens; `close()` stops it, every session and every open request. */
export async function startHttpServer(options: HttpOptions = {}): Promise<{ server: Server; url: string; close: () => Promise<void> }> {
  const host = options.host ?? "127.0.0.1";
  const path = options.path ?? "/mcp";
  if (!isLoopback(host) && !options.token) throw new Error(`Listening on ${host} needs a bearer token; pass one or bind 127.0.0.1.`);
  const expected = options.token ? digest(options.token) : undefined;
  const sessions = new Map<string, NodeStreamableHTTPServerTransport>();
  let allowedHosts: Set<string> = new Set();
  const report = (error: Error) => process.stderr.write(`office-mcp: request failed: ${error.message}\n`);
  // 2026-07-28 only: 2025-era traffic goes to the sessions below.
  const modern = createMcpHandler(() => createOfficeServer(options), { legacy: "reject", maxRequestBodySize: MAX_BODY_BYTES, onerror: report });
  const serveModern = toNodeHandler(modern, { onerror: report, maxRequestBodySize: MAX_BODY_BYTES });

  const http = createServer(async (req, res) => {
    try {
      const url = new URL(req.url ?? "/", "http://localhost");
      if (url.pathname !== path) return send(res, 404, "Not found");
      // DNS rebinding: on a loopback address, a browser page must not reach us through another name.
      if (isLoopback(host) && !allowedHosts.has(String(req.headers.host ?? "").toLowerCase())) return send(res, 403, "Host not allowed");
      const origin = req.headers.origin;
      if (origin && isLoopback(host)) {
        let originHost = "";
        try {
          originHost = new URL(origin).host.toLowerCase();
        } catch {}
        if (!allowedHosts.has(originHost)) return send(res, 403, "Origin not allowed");
      }
      if (expected) {
        const auth = String(req.headers.authorization ?? "");
        const given = auth.startsWith("Bearer ") ? digest(auth.slice(7)) : undefined;
        if (!given || !timingSafeEqual(given, expected)) return send(res, 401, "Unauthorized", { "www-authenticate": "Bearer" });
      }

      const sessionId = req.headers["mcp-session-id"];
      const existing = typeof sessionId === "string" ? sessions.get(sessionId) : undefined;
      if (req.method === "POST") {
        let body: unknown;
        try {
          body = await readBody(req);
        } catch (error) {
          return (error as Error).message === "too_large" ? send(res, 413, "Request too large") : send(res, 400, "Body is not JSON");
        }
        // A request that carries the 2026-07-28 `_meta` envelope; the SDK decides, so the two never disagree.
        if (!(await isLegacyRequest(await toWebRequest(req, body), body))) return await serveModern(req, res, body);
        if (existing) return await existing.handleRequest(req, res, body);
        if (sessionId !== undefined || !isInitializeRequest(body)) return send(res, 400, "No valid session; start with initialize");
        if (sessions.size >= MAX_SESSIONS) return send(res, 503, "Too many sessions");
        const transport = new NodeStreamableHTTPServerTransport({
          sessionIdGenerator: () => randomUUID(),
          onsessioninitialized: (id) => {
            sessions.set(id, transport);
          },
        });
        transport.onclose = () => {
          if (transport.sessionId) sessions.delete(transport.sessionId);
        };
        await connectOfficeServer(createOfficeServer(options), transport);
        return await transport.handleRequest(req, res, body);
      }
      if (req.method === "GET" || req.method === "DELETE") {
        if (!existing) return send(res, 400, "No valid session");
        return await existing.handleRequest(req, res);
      }
      return send(res, 405, "Method not allowed", { allow: "GET, POST, DELETE" });
    } catch (error) {
      report(error as Error);
      if (!res.headersSent) send(res, 500, "Internal error");
    }
  });

  await new Promise<void>((done, fail) => {
    http.once("error", fail);
    http.listen(options.port ?? 8765, host, () => done());
  });
  const { port } = http.address() as AddressInfo;
  allowedHosts = new Set([`127.0.0.1:${port}`, `localhost:${port}`, `[::1]:${port}`, `${host.includes(":") ? `[${host}]` : host}:${port}`.toLowerCase()]);
  const shown = host.includes(":") ? `[${host}]` : host;
  return {
    server: http,
    url: `http://${shown}:${port}${path}`,
    close: async () => {
      await Promise.all([...sessions.values()].map((t) => t.close()));
      await modern.close();
      await new Promise<void>((done) => http.close(() => done()));
    },
  };
}

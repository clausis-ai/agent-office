// MCP server for the Office tools. Run it with `npx @vatsonai/office-mcp`, or
// embed it: startStdioServer(), startHttpServer(), or createOfficeServer() +
// connectOfficeServer() with any MCP transport.

export { type HttpOptions, isLoopback, MAX_BODY_BYTES, MAX_SESSIONS, startHttpServer } from "./http";
export {
  connectOfficeServer,
  createOfficeServer,
  EMBED_LIMIT_BYTES,
  fileUri,
  type OfficeMcpOptions,
  resolveOptions,
  type ResolvedOptions,
  startStdioServer,
} from "./server";
export { VERSION } from "./version";

import { startHttpServer, startStdioServer } from "@vatsonai/office-mcp";

const options = { outDir: "/srv/office-output", allowDirs: ["/srv/inbox"], locale: "de-DE" };

if (process.argv.includes("--http")) {
  // Streamable HTTP on 127.0.0.1:8765, clients must send the bearer token.
  const { url } = await startHttpServer({ ...options, token: process.env.OFFICE_MCP_TOKEN });
  console.error(`MCP endpoint: ${url}`);
} else {
  await startStdioServer(options); // what `npx @vatsonai/office-mcp` does
}

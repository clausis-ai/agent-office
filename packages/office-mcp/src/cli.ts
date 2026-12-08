#!/usr/bin/env node
// `vatson-office-mcp` command line: stdio by default, Streamable HTTP with --http.
// Logs go to stderr only (stdout carries the stdio protocol). The bearer
// token is read from the environment variable named by --token-env and is
// never printed.

import { parseArgs } from "node:util";

import { startHttpServer } from "./http";
import { type OfficeMcpOptions, startStdioServer } from "./server";
import { VERSION } from "./version";

const HELP = `Usage: vatson-office-mcp [options]

MCP server with eleven tools: create_workbook, create_deck, create_document,
write_csv, read_text, preview_file, extract_style, export_pdf, edit_workbook,
edit_document, edit_deck; and the prompt office-files.

Files
  --out <dir>             folder for created files (default ./office-output)
  --allow-dir <dir>       folder the tools may read files from; repeat for more
                          (default: the working directory; --out is always allowed)
  --embed-max-bytes <n>   also embed created files up to n bytes in the
                          result as base64 (default 0: never; at most 5242880)

Behaviour
  --locale <tag>          BCP 47 tag used when a spec names none (default en-US)
  --max-read-chars <n>    longest text read_text returns (default 100000)
  --no-mark-hidden        leave hidden sheets, rows, slides and comments out of
                          read_text (default: include them, marked)
  --recalc <auto|never>   fill formula results (default auto)
  --render <auto|never>   draw preview_file pages with LibreOffice on this
                          machine when it is installed (default auto)

Transport
  --http                  serve Streamable HTTP instead of stdio
  --host <addr>           HTTP address (default 127.0.0.1)
  --port <n>              HTTP port (default 8765)
  --token-env <NAME>      require "Authorization: Bearer <token>", the token
                          read from environment variable NAME; required when
                          --host is not a loopback address

  -h, --help              show this help
  -v, --version           show the version
`;

function fail(message: string): never {
  process.stderr.write(`office-mcp: ${message}\n`);
  process.exit(2);
}

function int(value: string | undefined, name: string): number | undefined {
  if (value === undefined) return undefined;
  const n = Number(value);
  if (!Number.isInteger(n) || n < 0) fail(`${name} must be a whole number`);
  return n;
}

function parseCli() {
  return parseArgs({
    options: {
      out: { type: "string" },
      "allow-dir": { type: "string", multiple: true },
      "embed-max-bytes": { type: "string" },
      locale: { type: "string" },
      "max-read-chars": { type: "string" },
      "no-mark-hidden": { type: "boolean" },
      recalc: { type: "string" },
      render: { type: "string" },
      http: { type: "boolean" },
      host: { type: "string" },
      port: { type: "string" },
      "token-env": { type: "string" },
      help: { type: "boolean", short: "h" },
      version: { type: "boolean", short: "v" },
    },
    strict: true,
  }).values;
}

async function main(): Promise<void> {
  let values: ReturnType<typeof parseCli>;
  try {
    values = parseCli();
  } catch (error) {
    fail(`${(error as Error).message}\n\n${HELP}`);
  }
  if (values.help) return void process.stdout.write(HELP);
  if (values.version) return void process.stdout.write(`${VERSION}\n`);

  const recalc = values.recalc;
  if (recalc !== undefined && recalc !== "auto" && recalc !== "never") fail("--recalc must be auto or never");
  const render = values.render;
  if (render !== undefined && render !== "auto" && render !== "never") fail("--render must be auto or never");
  const options: OfficeMcpOptions = {
    outDir: values.out,
    allowDirs: values["allow-dir"],
    embedMaxBytes: int(values["embed-max-bytes"], "--embed-max-bytes"),
    locale: values.locale,
    maxReadChars: int(values["max-read-chars"], "--max-read-chars"),
    markHidden: !values["no-mark-hidden"],
    recalc,
    render,
  };

  let token: string | undefined;
  const tokenEnv = values["token-env"];
  if (tokenEnv !== undefined) {
    if (!values.http) fail("--token-env needs --http");
    token = process.env[tokenEnv];
    if (!token) fail(`environment variable ${tokenEnv} is empty or not set`);
  }

  try {
    if (values.http) {
      const { url } = await startHttpServer({ ...options, host: values.host, port: int(values.port, "--port"), token });
      process.stderr.write(`office-mcp ${VERSION}: Streamable HTTP on ${url}${token ? " (bearer token required)" : ""}\n`);
      return;
    }
    if (values.host || values.port) fail("--host and --port need --http");
    await startStdioServer(options);
  } catch (error) {
    fail((error as Error).message);
  }
}

await main();

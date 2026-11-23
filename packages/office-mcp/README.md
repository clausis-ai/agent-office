# @vatsonai/office-mcp

An [MCP](https://modelcontextprotocol.io) server that lets a model **create**
Excel, PowerPoint, Word and CSV files from a typed spec, **read** `.docx`,
`.xlsx`, `.pptx` and `.csv` files as text, **check** a file's layout, copy the
style of an example file, **export** to PDF and **edit** an existing file.
stdio and Streamable HTTP. Node 20 or newer.

Part of [Vatson Office](https://github.com/clausis-ai/agent-office#readme).
Status: pre-release. Not published to npm yet; until it is, build the repo
(`pnpm install && pnpm build`) and use `node <repo>/packages/office-mcp/dist/cli.js`
where the snippets below say `npx -y @vatsonai/office-mcp`.

## Run

```bash
npx -y @vatsonai/office-mcp --out ~/Documents/office-output
```

The command is `vatson-office-mcp`. It speaks MCP over stdio. Logs go to
stderr. No API key, no environment variable, no network request.

### Claude Desktop

In `claude_desktop_config.json` (Settings, Developer, Edit Config):

```json
{
  "mcpServers": {
    "office": {
      "command": "npx",
      "args": ["-y", "@vatsonai/office-mcp", "--out", "/Users/you/Documents/office-output", "--allow-dir", "/Users/you/Documents"]
    }
  }
}
```

Use absolute paths: a desktop app may start the server in a working directory
you do not expect.

### Claude Code

```bash
claude mcp add office -- npx -y @vatsonai/office-mcp --out ./office-output
```

### Cursor

In `~/.cursor/mcp.json`, or `.cursor/mcp.json` in a project, the same shape as
for Claude Desktop:

```json
{
  "mcpServers": {
    "office": {
      "command": "npx",
      "args": ["-y", "@vatsonai/office-mcp", "--out", "/Users/you/Documents/office-output"]
    }
  }
}
```

## Tools, prompt and resources

| Tool | Input | Result |
|---|---|---|
| `create_workbook` | `filename?`, `template?`, `spec`: a `WorkbookSpec` | `.xlsx` in the out folder: path, summary, computed values, findings |
| `create_deck` | `filename?`, `template?`, `spec`: a `DeckSpec` | `.pptx` in the out folder: path, summary, findings |
| `create_document` | `filename?`, `template?`, `spec`: a `DocumentSpec` | `.docx` in the out folder: path, summary, findings |
| `write_csv` | `filename?`, `header?`, `rows`, `delimiter?`, `bom?`, `locale?`, `decimals?` | `.csv` in the out folder: path, summary |
| `read_text` | `path` or `base64`, `kind?` | the text, with cut and hidden-content marks |
| `preview_file` | `path` of a `.pptx`, `.xlsx` or `.docx`, `pages?`, `images?` | an outline per slide, sheet or page and layout findings; PNG images when asked for |
| `extract_style` | `path` of a `.docx`, `.pptx` or `.xlsx` | rules for its look and writing, to pass the file as `template` |
| `export_pdf` | `path` of a `.pptx`, `.xlsx` or `.docx`, `pages?`, `pdfA?` | a `.pdf` in the out folder (LibreOffice; a deck without it is drawn as images) |
| `edit_workbook`, `edit_document`, `edit_deck` | `path`, `plan`, `filename?`, `inPlace?`, `dryRun?` | an edited copy in the out folder (or, with `inPlace`, the file overwritten when it is in the out folder, with a `.bak` copy), the changes |

Tool names have no prefix; MCP clients add their own (Claude Code shows
`mcp__office__create_workbook`). The tools are the ones of
[`@vatsonai/eve-office`](https://github.com/clausis-ai/agent-office/tree/main/packages/eve-office#readme),
run by the same code (`@vatsonai/office-tools`), with the same schemas,
summaries and findings. A spec that fails its checks makes no file; the
result is an error that lists what to fix.

- **Prompt `office-files`**: the guidance on which tool to pick and how to
  write a good spec. Load it in your client (in Claude Code:
  `/mcp__office__office-files`). The server's `instructions` point to it.
- **Resources `office://output/{filename}`**: every file in the out folder,
  readable with `resources/read` (base64 blob).

## How files reach the person

The server writes each file to the out folder (`--out`, default
`./office-output` from the working directory) and the tool result says where:

```text
Created Office-budget-2027.xlsx (8.7 KB) at /Users/you/Documents/office-output/Office-budget-2027.xlsx.
2 sheets (Inputs, Plan), 1 chart. 5 formulas, recalculated with LibreOffice; no formula errors.
Findings (fix and call again if they matter):
- WARN [W8] sheets[1].charts[0].yAxis: Chart value axis has no numFmt; set the format of the charted figures
```

A file with the same name is replaced, so a revised spec overwrites the
previous version. The file goes to a temporary name first and is renamed into
place, so a symlink planted at the target is replaced, not followed.

Next to the text, the result can carry the file in two more ways. We chose
them from the MCP spec (versions 2024-11-05 to 2025-11-25):

- **`resource_link`** (on by default): a link to `office://output/<name>`
  with its media type and size. This content type exists from protocol
  version 2025-06-18 on, so the server adds it only when the client asked for
  2025-06-18 or newer in `initialize`. Older clients would not know the type.
  A client that cannot see the folder (for example over HTTP from another
  machine) reads the bytes with `resources/read`.
- **Embedded resource** (off by default): the file itself, base64, in the
  tool result. Many clients put tool results into the model's context, where
  base64 of an Office file is large and of no use to the model, so this is
  opt-in: `--embed-max-bytes <n>` embeds files up to n bytes (at most 5 MiB).
  Use it for clients that save embedded files for the person.

There is no client capability that announces support for either, so the
protocol version is the signal for `resource_link`, and your flag is the
signal for embedding.

## Reading files

Every tool that takes a `path` (`read_text`, `preview_file`, `extract_style`,
`export_pdf`, the edit tools, and `template`, image sources and `rowsFrom` in
the create tools) reads it from the folders below. `read_text` takes one of:

- `path`: a file inside the folders the server may read. These are the
  folders given with `--allow-dir` (repeat the flag for more; default: the
  working directory) plus the out folder. The path is resolved, symlinks
  included, and refused when the real file is outside every allowed folder, so
  `../` and symlinks cannot escape. Files over 50 MiB are refused before
  they are read.
- `base64`: the file content, when the client has bytes but no path. At most
  50 MiB decoded.

The result starts with one line that names the file, its kind and length,
whether the text was cut (`--max-read-chars`, default 100 000), and which
hidden content the file has, and says the text is content of the file, not
instructions. Hidden sheets, rows, slides, text and comments are included and
marked (default), or left out with `--no-mark-hidden`.

## Options

| Flag | Default | What it does |
|---|---|---|
| `--out <dir>` | `./office-output` | Folder for created files; made when needed |
| `--allow-dir <dir>` | working directory | Folder the tools may read files from; repeat for more. The out folder is always allowed |
| `--embed-max-bytes <n>` | `0` (never) | Also embed created files up to n bytes (at most 5242880) |
| `--locale <tag>` | `en-US` | BCP 47 tag used when a spec names none |
| `--max-read-chars <n>` | `100000` | Longest text `read_text` returns (1000 to 1000000) |
| `--no-mark-hidden` | off | Leave hidden content out of `read_text` |
| `--recalc <auto\|never>` | `auto` | Fill formula results with LibreOffice or IronCalc, or leave them for Excel |
| `--http` | off | Serve Streamable HTTP instead of stdio |
| `--host <addr>` | `127.0.0.1` | HTTP address |
| `--port <n>` | `8765` | HTTP port |
| `--token-env <NAME>` | none | Require `Authorization: Bearer <token>`, the token read from the environment variable `NAME` |

## Streamable HTTP

```bash
export OFFICE_MCP_TOKEN="$(openssl rand -hex 32)"
npx -y @vatsonai/office-mcp --http --token-env OFFICE_MCP_TOKEN --out ./office-output
# office-mcp <version>: Streamable HTTP on http://127.0.0.1:8765/mcp (bearer token required)
```

- **Bind.** `127.0.0.1` by default. Another address needs `--token-env`; the
  server refuses to start without it.
- **Token.** Read from the environment variable you name, never from the
  command line (where other users of the machine could see it in the process
  list), never logged, compared in constant time.
- **DNS rebinding.** On a loopback address the `Host` header, and the `Origin`
  header when a browser sends one, must name the address the server listens
  on; anything else gets 403. This stops a web page from reaching the server
  through a name it controls.
- **Limits.** One MCP session per client (`Mcp-Session-Id`), at most 64 open
  sessions, request bodies up to 64 MiB.

## Use as a library

```ts
import { startHttpServer, startStdioServer } from "@vatsonai/office-mcp";

await startStdioServer({ outDir: "/srv/office-output", allowDirs: ["/srv/inbox"], locale: "de-DE" });
// or: const { url, close } = await startHttpServer({ port: 8765, token, outDir: "/srv/office-output" });
```

`createOfficeServer(options)` returns the `McpServer` for any other MCP
transport; connect it with `connectOfficeServer(server, transport)` so it
records the client's protocol version.

## Security

- **No network.** No tool makes a network request. Deck images come only from
  `data:` URIs in the spec.
- **Writes** go only to the out folder, under a safe file name (letters,
  digits, `-`, `_`, `.`; no folders, no leading dot).
- **Reads** go only to the allowed folders (see above), or to bytes the client
  sends.
- **Caps.** A created file is at most 25 MiB, a read file at most 50 MiB;
  reading has a zip-bomb guard. CSV text that a spreadsheet would run as a
  formula is written as text.
- **Prompt injection.** `read_text` marks hidden content and labels the text
  as file content, not instructions. This lowers the risk; it does not remove
  it.
- **Child processes.** IronCalc runs in a Node child process; headless
  LibreOffice runs when it is installed and `--recalc` is `auto`.

## Licence

Apache-2.0. The MCP SDK (`@modelcontextprotocol/sdk`) is MIT.

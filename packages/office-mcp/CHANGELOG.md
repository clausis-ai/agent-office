# @vatsonai/office-mcp

## 0.2.0

### Minor Changes

- The server speaks MCP 2026-07-28: a client asks `server/discover` instead of the `initialize` handshake, and requests are stateless, with no `Mcp-Session-Id`. Clients of the 2025-era versions (2025-06-18, 2025-11-25 and older) still work, over stdio and HTTP, with sessions over HTTP as before. The tools, their schemas, the prompt, the resources and every flag are unchanged.

  The package is built on the v2 MCP SDK (`@modelcontextprotocol/server`) instead of `@modelcontextprotocol/sdk` 1.x. For library users:

  - `createOfficeServer()` returns the v2 `McpServer`. Pass it as a factory to `serveStdio` or `createMcpHandler` to serve both protocol eras.
  - `startStdioServer()` resolves to a handle with `close()`, not to the `McpServer`.
  - `connectOfficeServer()` connects one transport and speaks only the 2025-era protocol.
  - A tool name the server does not have is now a JSON-RPC error, not an error result.
  - Tools no longer list `execution: { taskSupport: "forbidden" }`; the v2 SDK has no tasks.
  - The stdio transport reads messages up to 64 MiB, the same as the HTTP body limit.

- A preview of each made file in the chat, for clients that show MCP Apps (Claude, ChatGPT, VS Code, Goose and others). When a client declares the `io.modelcontextprotocol/ui` extension, `create_workbook`, `create_deck`, `create_document` and the edit tools point to the view `ui://office/preview.html`, and their results add `structuredContent` (the file's name, path, size and URI, and an outline) and PNG images of the first 3 pages in `_meta` (at most 800 px wide and 300 KB together). The view shows the pages, the file name and size, and buttons to show more pages, export a PDF and save the file. Clients without MCP Apps get exactly what they got before.

### Patch Changes

- The package names its MCP Registry entry (`mcpName`), so the server can be listed in the official MCP Registry.
- Updated dependencies
  - @vatsonai/office-tools@0.2.0

## 0.1.0

### Minor Changes

- First public release, 0.1.0.

  - `@vatsonai/office-spec`: zod schemas for `WorkbookSpec`, `DeckSpec` and `DocumentSpec`, with parse, normalise, spec checks, design rules, locale conventions and the `[[placeholder]]` mark.
  - `@vatsonai/office-compile`: `WorkbookSpec` to `.xlsx` (live formulas, tables, named ranges, conditional formats, validation, native charts, formula results from LibreOffice or IronCalc), `DeckSpec` to `.pptx` (slide kinds from title to closing, native charts, a theme), `DocumentSpec` to `.docx` (heading styles, Word numbering, clause lists, tables, images, a table of contents, footnotes, comments, tracked changes, sections), rows to `.csv` (formula-injection guard), templates for all three formats, review findings, and no program name in the file metadata (provenance properties only when asked for).
  - `@vatsonai/office-render`: layout preview with findings (levels 1, 1.5 and 2), PDF export (LibreOffice, or slides drawn as images), recalculation and package validation, with headless LibreOffice and Poppler when they are installed.
  - `@vatsonai/office-read`: `.docx`, `.xlsx`, `.pptx` and `.csv` to text, with size caps, a zip-bomb guard and a mark on hidden content.
  - `@vatsonai/office-style`: the style of a `.docx`, `.pptx` or `.xlsx` as a profile, plain rules and a writing check.
  - `@vatsonai/office-edit`: edit an existing `.xlsx`, `.docx` or `.pptx` with a validated plan; the parts you do not touch stay byte-identical.
  - `@vatsonai/office-tools`: the framework-free core of the eleven tools (`create_workbook`, `create_deck`, `create_document`, `write_csv`, `read_text`, `preview_file`, `extract_style`, `export_pdf`, `edit_workbook`, `edit_document`, `edit_deck`) over a `ToolHost`, with the input schemas, the model text and the `office-files` guidance.
  - `@vatsonai/eve-office`: an eve extension with the eleven tools and the `office-files` skill. Made files go to the session sandbox under `office/`. Config: `locale`, `maxReadChars`, `markHidden`, `recalc`, `provenance`.
  - `@vatsonai/office-mcp`: an MCP server with the eleven tools, the `office-files` prompt and the made files as resources, over stdio (`npx @vatsonai/office-mcp`) and Streamable HTTP.
  - `@vatsonai/ai-sdk-office`: AI SDK tools (`officeTools()`, `officeSystemPrompt`) for `ai` 6 and 7.

### Patch Changes

- Updated dependencies
  - @vatsonai/office-tools@0.1.0

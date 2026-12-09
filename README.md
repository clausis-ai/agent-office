<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="docs/assets/logo/vatson-office-lockup-dark.svg">
    <img src="docs/assets/logo/vatson-office-lockup-light.svg" alt="Vatson Office: a page with a folded corner, a small grid and two calm eyes" height="64">
  </picture>
</p>

<p align="center">
  <strong>Real Word, Excel, PowerPoint and CSV files from your AI agent, and reading them back as text.</strong>
</p>

<p align="center">
  <a href="LICENSE"><img src="https://img.shields.io/badge/licence-Apache--2.0-blue.svg" alt="Licence: Apache-2.0"></a>
  <a href="https://www.npmjs.com/package/@vatsonai/office-mcp"><img src="https://img.shields.io/npm/v/@vatsonai/office-mcp?label=npm" alt="npm: @vatsonai/office-mcp"></a>
  <a href="https://github.com/vatson-ai/agent-office/actions/workflows/ci.yml"><img src="https://github.com/vatson-ai/agent-office/actions/workflows/ci.yml/badge.svg" alt="CI"></a>
  <a href="https://office.vatson.ai"><img src="https://img.shields.io/badge/docs-office.vatson.ai-1f6bff" alt="Docs: office.vatson.ai"></a>
</p>

A model writes a typed spec. Vatson Office checks it and builds a real Office
file: live formulas, native charts, real heading styles and Word numbering.
The model gets back the file path and a short list of findings, so it can fix
the spec and call again. Attachments go the other way: an Office file in,
plain text out, with hidden content marked.

**Docs: [office.vatson.ai](https://office.vatson.ai)**

<p align="center">
  <img src="docs/assets/samples/hero.png" alt="Three files the tools made: a cash-flow workbook with input cells, monthly formulas and a column chart; a deck slide with a native column chart and two key figures; an expense policy with headings and a table of limits" width="100%">
</p>

Real files the tools made, rendered with LibreOffice. More in the
[example files](examples/files/README.md).

Edits work on existing files too. Here a services agreement (left) gets a
redline (right): two changed terms, a new clause and the clause number that
moves with it, all as tracked changes the other side can accept or reject.

<p align="center">
  <img src="docs/assets/samples/redline.png" alt="A services agreement before and after an edit: changed numbers struck through and underlined, a new data protection clause underlined, change bars in the margin" width="100%">
</p>

## Add it to your agent

No API key, no account. The server runs on your machine and saves files to
`./office-output`.

| Agent | Run this |
|---|---|
| Claude Code | `claude mcp add office -- npx -y @vatsonai/office-mcp` |
| Codex | `codex mcp add office -- npx -y @vatsonai/office-mcp` |
| VS Code | `code --add-mcp '{"name":"office","command":"npx","args":["-y","@vatsonai/office-mcp"]}'` |
| Cursor | [Add to Cursor](https://cursor.com/en/install-mcp?name=office&config=eyJjb21tYW5kIjoibnB4IiwiYXJncyI6WyIteSIsIkB2YXRzb25haS9vZmZpY2UtbWNwIl19) |
| Claude Desktop and others | `"office": { "command": "npx", "args": ["-y", "@vatsonai/office-mcp"] }` under `mcpServers` |
| AI SDK | `npm i @vatsonai/ai-sdk-office ai`, then `tools: officeTools({ onFile })` ([guide](https://office.vatson.ai/docs/getting-started#ai-sdk)) |
| eve | `eve registry add '@vatsonai=https://office.vatson.ai/r/{name}.json'` then `eve add @vatsonai/office` |

Then ask for a file: *"Make me a 12-month cash-flow plan as an Excel workbook
with a chart."*

**Skills.** [`skills/`](skills) has Agent Skills (a folder with a `SKILL.md`)
that teach an agent to use the tools well: `office-files` for every format,
and `office-excel`, `office-word`, `office-powerpoint`, `office-csv` and
`office-pdf` for one format each. Copy a folder into your agent's skills
folder, for example `cp -r skills/office-excel ~/.claude/skills/`. Each skill
says how to add the MCP server when the tools are missing.

Each skill also has playbooks in its `references/` folder for common jobs: a
financial model, a data analysis, a tracker, a report, a letter, a contract
and its redline, a pitch deck, a business review, and changing a file the
person gave you. A playbook gives the steps, the checks and a complete example
call that builds with no findings. The MCP server offers the same playbooks as
prompts (`office-playbook-<name>`) and resources (`office://playbooks/<name>`).

![How it works: the model writes a spec, office-spec checks it, office-compile builds the file and sends findings back; office-read turns attachments into text](docs/diagrams/01-how-it-works.svg)

## 30-second example

The engines are plain TypeScript libraries; the tools call the same code.

```bash
npm i @vatsonai/office-compile @vatsonai/office-spec
```

<!-- snippet: examples/readme/build-workbook.ts -->
```ts
import { writeFile } from "node:fs/promises";
import { buildWorkbook } from "@vatsonai/office-compile";
import type { WorkbookSpecInput } from "@vatsonai/office-spec";

const spec: WorkbookSpecInput = {
  locale: "en-US",
  sheets: [
    {
      name: "Plan",
      cells: [
        { ref: "A1", value: "Unit price" }, { ref: "B1", value: 120, role: "input" },
        { ref: "A2", value: "Units" }, { ref: "B2", value: 40, role: "input" },
        { ref: "A3", value: "Revenue" }, { ref: "B3", formula: "=B1*B2" },
      ],
    },
  ],
};

const result = await buildWorkbook(spec);
if (result.ok) await writeFile("plan.xlsx", result.bytes);
else console.error(result.feedback); // what to fix, one line per issue
```

A spec that fails its checks makes no file. The result says what to fix, by
spec path, and the model calls again:

```text
ERROR sheets[0].cells[1].formula: Formula refers to sheet "Sheet2", which does not exist; the sheets are: "Plan"
```

## The tools

| Create | Edit | Inspect |
|---|---|---|
| `create_workbook`, `create_deck`, `create_document`, `write_csv` | `edit_workbook`, `edit_document`, `edit_deck` | `read_text`, `preview_file`, `extract_style`, `export_pdf` |

The create tools also take `template`: an example file whose theme, styles
and layouts the new file takes. Inputs and results of every tool:
[tools reference](https://office.vatson.ai/docs/reference/tools).

## Packages

| Package | What it does |
|---|---|
| [`@vatsonai/office-mcp`](packages/office-mcp/README.md) | MCP server (stdio and Streamable HTTP) with the eleven tools |
| [`@vatsonai/ai-sdk-office`](packages/ai-sdk-office/README.md) | AI SDK tools: `officeTools()` and `officeSystemPrompt` |
| [`@vatsonai/eve-office`](packages/eve-office/README.md) | the eve extension: eleven tools and the `office-files` skill |
| [`@vatsonai/office-tools`](packages/office-tools/README.md) | the framework-free core of the tools, shared by the three above |
| [`@vatsonai/office-spec`](packages/office-spec/README.md) | zod schemas for `WorkbookSpec`, `DeckSpec` and `DocumentSpec`, checks and design rules |
| [`@vatsonai/office-compile`](packages/office-compile/README.md) | spec to `.xlsx`, `.pptx` and `.docx`, rows to `.csv` |
| [`@vatsonai/office-read`](packages/office-read/README.md) | `.docx`, `.xlsx`, `.pptx` and `.csv` to text |
| [`@vatsonai/office-edit`](packages/office-edit/README.md) | edit existing files; untouched parts stay byte-identical |
| [`@vatsonai/office-style`](packages/office-style/README.md) | the style of an example file as rules and a writing check |
| [`@vatsonai/office-render`](packages/office-render/README.md) | render, recalculate and validate with LibreOffice and Poppler, when installed |

## Security in one paragraph

No tool makes a network request, the packages send no telemetry and need no
key. Made files are capped at 25 MiB and read files at 50 MiB, reading has a
zip-bomb guard, CSV text that a spreadsheet would run as a formula is written
as text, and `read_text` marks hidden content as file content, not
instructions. Details: [security and limits](https://office.vatson.ai/docs/security).
Report a vulnerability privately: [SECURITY.md](SECURITY.md).

## More

- [Getting started](https://office.vatson.ai/docs/getting-started): every agent, server options, LibreOffice
- [Spec reference](https://office.vatson.ai/docs/spec/workbook): workbook, deck, document and CSV fields
- [Templates](https://office.vatson.ai/docs/templates), [reading](https://office.vatson.ai/docs/reading), [editing](https://office.vatson.ai/docs/editing), [previews and findings](https://office.vatson.ai/docs/previews)
- [Design rules](docs/design-rules.md), [design notes](docs/design.md), [changelog](https://office.vatson.ai/docs/changelog)

Node 22 or newer (24 for `@vatsonai/eve-office`). LibreOffice and Poppler are
optional; with them you also get formula-error reports, page renders and PDF
export.

## Contributing

See [CONTRIBUTING.md](CONTRIBUTING.md) for the dev setup, the checks and
changesets. The docs site lives in [apps/docs](apps/docs). Please follow the
[code of conduct](CODE_OF_CONDUCT.md).

## Licence

Apache-2.0. See [LICENSE](LICENSE) and [NOTICE](NOTICE). Third-party licences:
[THIRD_PARTY_NOTICES](THIRD_PARTY_NOTICES).

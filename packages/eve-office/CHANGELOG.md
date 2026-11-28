# @vatsonai/eve-office

## 0.2.0

### Minor Changes

- The preview install adds `fonts-crosextra-carlito`, so Calibri files render with matching widths on Linux. The page estimate uses Calibri's taller line.

### Patch Changes

- Updated dependencies
- Updated dependencies
- Updated dependencies
  - @vatsonai/office-render@0.2.0
  - @vatsonai/office-spec@0.2.0
  - @vatsonai/office-compile@0.2.0
  - @vatsonai/office-tools@0.2.0
  - @vatsonai/office-edit@0.2.0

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
  - @vatsonai/office-spec@0.1.0
  - @vatsonai/office-compile@0.1.0
  - @vatsonai/office-render@0.1.0
  - @vatsonai/office-read@0.1.0
  - @vatsonai/office-style@0.1.0
  - @vatsonai/office-edit@0.1.0
  - @vatsonai/office-tools@0.1.0

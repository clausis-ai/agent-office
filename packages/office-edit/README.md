# @vatsonai/office-edit

Edit existing `.xlsx`, `.docx` and `.pptx` files with a JSON edit plan. The
parts of the file the plan does not touch stay byte-identical, so a file keeps
its styles, layouts and every part this package does not
know about. Built for agents: plans are zod-validated, a dry run reports the
changes, and an anchor that is not found comes back with the closest matches.

Part of [Vatson Office](https://github.com/clausis-ai/agent-office#readme).

## Install

```bash
npm i @vatsonai/office-edit
```

## Example

```ts
import { readFile, writeFile } from "node:fs/promises";
import { editWorkbook } from "@vatsonai/office-edit";

const result = await editWorkbook(await readFile("budget.xlsx"), {
  ops: [
    { op: "set_cell", sheet: "Q3", column: "Actual", row: "Marketing", value: 26500 },
    { op: "insert_rows", sheet: "Q3", before: "Travel", values: [["Insurance", 4000, 4100]] },
  ],
});
if (result.ok) await writeFile("budget-edited.xlsx", result.bytes!);
else console.log(result.error, result.candidates); // 'No row labelled "Marketin"', ["Marketing", ...]
```

`editDocument` and `editDeck` work the same way. `outlineWorkbook`,
`outlineDocument` and `outlineDeck` list the anchors a plan can use.

## Operations

**Workbooks** (`editWorkbook`)

- `set_cell`: a value, formula or style patch, by `ref` or by `column` header
  and `row` label. `YYYY-MM-DD` text becomes a date.
- `insert_rows`, `delete_rows`: formulas on every sheet, shared formulas,
  ranges, merged cells, defined names, tables, conditional formats, data
  validations, charts, comments and drawings follow. New rows take the formats
  and formulas of the row above. Deleted references become `#REF!` and are
  reported.
- `add_sheet`: a `SheetSpec` from `@vatsonai/office-spec`, with its styles,
  strings, tables and charts merged into the workbook.
- `rename_sheet`: every formula, name, chart and hyperlink that names it.
- After the ops, formulas are recalculated with LibreOffice when it is
  installed and only the cached values are copied back; otherwise the file asks
  Excel to recalculate on open. Chart caches over edited sheets are refreshed.

**Documents** (`editDocument`)

- `replace_text` across split runs, keeping each run's formatting; `all`,
  `matchCase`, `within` a section.
- `fill_placeholders`: `{{Name}}`, `[[Name]]` in the body, tables, headers and
  footers.
- `insert_blocks`: `DocumentSpec` blocks (headings, paragraphs, lists, tables,
  page breaks) before or after a paragraph or at the end of a section, in the
  document's own heading styles, numbering and table style.
- `delete_section`, `delete_paragraph`, `replace_paragraph`.
- `track: { author }` records every op as tracked changes.

**Decks** (`editDeck`)

- `replace_text`, `set_text` on a placeholder or shape, keeping formatting and
  paragraph levels.
- `add_slide`: a `DeckSpec` slide (title, bullets, two columns, table, chart,
  stat, section, closing) on the deck's own layouts; charts take the theme's
  colours.
- `delete_slide`, `move_slide`: relationships, notes, sections and unused
  parts follow.
- `update_chart`: categories and series, with the caches and the embedded
  workbook.

## Limits

No column insert or delete. Tracked changes in Word only. Scatter and bubble
charts cannot be updated, and `imageText` slides cannot be added. Encrypted and
legacy binary files are rejected.

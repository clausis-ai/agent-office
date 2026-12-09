# Changing a workbook the person gave you

Use this when: The person attached an .xlsx and asks to update figures, add rows, sheets or months, fix formulas or change a chart.

Their workbook holds formulas, formats and links you cannot see in a quick
look. Change only what they asked for, with `edit_workbook`; never rebuild it
with `create_workbook`.

## Steps

1. `read_text` the file. Note the sheet names, the header row of each block,
   the row labels and where totals sit.
2. Write one plan with every change. Anchor cells by `column` header and `row`
   label as the file spells them; use A1 refs only where no label exists.
3. Run it with `dryRun: true` when the file is large or the anchors are
   unsure; the result shows what each op would touch.
4. Run it for real, then `read_text` the new copy and check the changed
   figures and every total that depends on them.
5. Tell the person in a sentence or two what changed and which totals moved.

## Common jobs

- **Update figures**: `set_cell` with `column` and `row`. A cell that holds a
  formula is a formula for a reason: change its inputs, not the formula,
  unless the formula is wrong.
- **Add a line to a block**: `insert_rows` `before` the total row's label, so
  the new row falls inside the `SUM` range and the total picks it up. Check
  the total afterwards.
- **Add a month or a period**: add the column's cells with `set_cell` and
  extend the totals that should include it.
- **New sheet**: `add_sheet` with a sheet from the workbook spec; its formulas
  may refer to the existing sheets by name.
- **Rename a sheet**: `rename_sheet`; formulas and charts that refer to it are
  rewritten.
- **Chart over other data**: `update_chart` with the new series by column
  header.

## Rules

- Keep their formats, colours and layout. Do not add titles, notes or
  formatting they did not ask for.
- If a change cannot be made with the edit ops, make the changes that can be
  made and say plainly which one is left and why.
- Findings about parts of their file you did not touch are information for
  the person, not errors for you to fix.

## Example edit

Changing assumptions in a model: a new price and churn rate on the Inputs sheet. The `edit_workbook` call:

```json
{
  "path": "subscription-plan.xlsx",
  "plan": {
    "ops": [
      {"op":"set_cell","sheet":"Inputs","ref":"B8","value":59},
      {"op":"set_cell","sheet":"Inputs","ref":"B7","value":0.015}
    ]
  }
}
```

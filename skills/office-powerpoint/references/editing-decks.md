# Changing a deck the person gave you

Use this when: The person attached a .pptx and asks to update figures or text, add, remove or reorder slides, or refresh a chart.

Their deck has its own masters, layouts and colours. Change it with
`edit_deck`; never rebuild it with `create_deck`.

## Steps

1. `read_text` the deck, or run the plan with `dryRun: true`, to see each
   slide's title, shapes and charts as the file names them.
2. Anchor each op on a slide by its title text (or number) and on a shape by
   `placeholder`, its `name` from the outline, or text it contains.
3. Put every change in one plan: `set_text`, `replace_text`, `update_chart`,
   `add_slide`, `delete_slide`, `move_slide`.
4. Preview the new copy and check the slides you changed, then say in a
   sentence what changed.

## Common jobs

- **New figures in a chart**: `update_chart` with the new categories and
  series values; the chart keeps its colours and axes.
- **A wording change everywhere** (a product name, a date): `replace_text`
  without `slide`, with `notes: true` when the notes must change too.
- **A new slide**: `add_slide` with a slide from the deck spec. It takes the
  layout that matches its kind, or the one you name with `layout` from the
  outline. Check it in the preview; if it does not match the deck, say so.
- **Reorder**: `move_slide` by title.

## Rules

- Keep their wording style, capitalisation and colours.
- Do not restyle slides you were not asked to change.
- If a change is not possible with the edit ops (a new shape, a picture swap),
  make the rest and tell the person which part is left.

## Example edit

Updating a review deck: corrected September figure, a new title and one slide moved. The `edit_deck` call:

```json
{
  "path": "q3-support-review.pptx",
  "plan": {
    "ops": [
      {
        "op": "update_chart",
        "slide": "Volume grew every month of the quarter",
        "categories": ["July","August","September"],
        "series": [{"name":"Tickets","values":[2540,2750,3010]}]
      },
      {
        "op": "set_text",
        "slide": "Volume grew every month of the quarter",
        "shape": {"placeholder":"title"},
        "text": "Volume grew every month, to 3,010 in September"
      },
      {"op":"move_slide","slide":"What worked and what did not","to":3}
    ]
  }
}
```

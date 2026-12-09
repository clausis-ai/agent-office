---
"@vatsonai/office-spec": minor
"@vatsonai/office-compile": minor
"@vatsonai/office-tools": patch
---

Decks:

- A chart with a second value axis formats each axis on its own. Use `secondaryNumFmt` for the rate, for example `0%` beside amounts in `#,##0`. Without it, a second series that reads as shares gets `0%`. A percent format over amounts is now a warning.
- `color` on a chart series keeps a brand colour.
- The deck's colours and fonts are written into the theme, so new shapes, charts and slides made in PowerPoint match the deck.
- Title and closing slides carry a real title placeholder, for accessibility checks, the outline view and edits.
- Table columns are never narrower than their longest word, including the bold header, so a word no longer breaks inside itself.
- `numbered: false` on a cards slide drops the number badges, for cards that are not a ranking (team members, options).
- A waterfall with `showValues` labels its bars, never the invisible base, and shows falls with a minus.
- The section-slide finding now fires above ten slides, as the guide says.
- With a template:
  - The spec's footer replaces the template's own footer line.
  - Slide numbers stay when a layout has no slide-number placeholder.
  - Cover text shows in a light colour on a dark cover when the template's text colour would not read there.
  - The contrast finding (D4) no longer reports the template's own colours, which the spec cannot change.

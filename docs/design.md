# Default design system

The compilers give every workbook, deck and document one look, so a deck and
the workbook behind it read as one set. The values live in
`packages/office-spec/src/design.ts` (`PALETTE`, `TYPE_SCALE`,
`SPACING_SCALE`); the compilers read them from there. A spec can still set
its own deck theme, workbook font or cell styles; these are the defaults.

The choices come from our blind A/B reviews of the files on the same
briefs: what reviewers marked down (pale headers, money without a currency,
tables without totals, thin slides, highlighted placeholders, a policy that
spills onto a second page) and what they rated well.

## Palette

| Token | Hex | Used for |
|---|---|---|
| `ink` | `1F2937` | Body text |
| `accent` | `1F3A5F` | Headings, header bands, title rules, chart series 1, card markers |
| `accent2` | `C2410C` | Highlights, chart series 2 |
| `muted` | `6B7280` | Captions, notes, footers, field labels |
| `rule` | `D1D5DB` | Table grid, hairlines |
| `surface` | `EEF2F7` | Totals rows in documents (cards use the accent at about 8%) |
| `onAccent` | `FFFFFF` | Text on the accent |
| `placeholder` | `A4161A` | `[[...]]` on light backgrounds, bold, no fill (7.8:1 on white) |
| `placeholderOnDark` | `FFB4A9` | `[[...]]` on dark backgrounds: cover slides, header bands (6.8:1 on the accent) |
| `positive` / `negative` / `caution` | `15803D` / `B91C1C` / `B45309` | + / - / ! markers, status words (on track, late, at risk) |
| `inputText` / `inputFill` | `0000FF` / `FFF2CC` | Workbook input cells (the finance convention) |

Rules:

- One accent per file. The dark blue prints well in black and white and reads
  as business; a spec may pick another accent for a brand.
- Placeholders are text, never a box: bold dark red on light backgrounds,
  light coral on dark ones. A workbook input that is a placeholder keeps its
  pale yellow input fill.
- Headers are a dark band with white bold text, in workbooks (loose header
  rows and tables), deck tables and document tables. A pale header fill is
  replaced by the band.

## Type scale

| Format | Role | Size (pt) |
|---|---|---|
| Deck (13.33 x 7.5 in) | Cover title / section title | 40 / 36 |
| | Slide title (steps down to 28, 24, 22 to fit two lines) | 32 |
| | Body text (steps down to fit) | 22 to 16 |
| | Card title / card text | 20 to 14 / 16 to 12 |
| | Captions, axis labels | 14 |
| | Footer, slide number | 10 |
| Document | Title | 22 |
| | Heading 1 / 2 / 3 | 14 / 12 / 11 |
| | Body | 10.5 |
| | Table text | 10 |
| | Caption, footer | 9 |
| Workbook | Sheet title | 14 |
| | Cells | 10 (the workbook font) |
| | Notes under tables | 9, italic, grey |

One font family per file (Arial by default). Hierarchy comes from size,
weight and the accent colour, not from more fonts.

## Spacing scale

- Documents (twips, 1/20 pt): 6 pt after a paragraph, 1.1 line spacing, 3 pt
  after a list item, 12 pt before and 4 pt after a level-1 heading, table
  cells padded 3.5 pt top and bottom and 5.5 pt left and right. The title
  block (title, one metadata line) closes with an accent rule. A short policy
  fits its page; the preview reports a spill.
- Decks (inches): 0.6 in side margins, the title band at 0.38 in, the body
  from 1.55 in to 6.75 in, 0.25 in between cards and inside them. A group
  (cards, stats, a short table, a timeline) is centred in the body by its
  measured height.

## Structure defaults

- Totals: deck and document tables take `total` (the compiler sums figure
  columns and writes `[[Total <column>]]` under placeholder columns). A
  workbook table's totals row sums its money columns unless told otherwise.
- Currency: a header or label that names a currency ("Budget (EUR)", "Opening
  cash (USD)", a header row whose corner cell says "EUR") puts it in every
  amount cell below or beside it, in the file's locale ("€1,200" in English,
  "1.200 €" in German, "1 200 Ft" in Hungarian). Counts, shares and rates stay
  bare.
- Notes: a workbook sheet's `notes` go one free row under its tables, small,
  italic and grey; a deck table's `note` is one line under the table.
- Structured slides: `cards` (risks with Impact, Likelihood, Mitigation; next
  steps with Owner, Due, Status; a summary list) and `decision` (the ask, then
  one labelled line per fact). Short card sets sit side by side, longer ones
  as bands.
- Charts: a chart with a value on every bar drops the value axis and its grid
  lines. Series take the accent, then the second accent.

## Checks

`preview_file` level 1 reports what reviewers penalise, each with the spec
change that fixes it: `table-no-total`, `money-no-currency`, `pale-header`,
`sparse-slide` (content under a quarter of the body height),
`single-element`, `monotone-deck` (three bullet or table slides in a row) and
`page-spill` (a short document running a little onto a second page).

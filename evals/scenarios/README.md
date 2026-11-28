# Scenario library

72 business document requests, as people type them, with deterministic
expectations on the file an agent makes. They cover the documents a company
asks for every week: budgets, cash flow, P&L, quotes, policies, minutes,
letters, CVs, invoices, pitch and board decks, CRM and accounting CSVs, and
edits to files people attach. All names, companies and figures are made up.

| File | full-data | no-data | input-file | edit | total |
|---|---|---|---|---|---|
| xlsx | 16 | 3 | 1 | 4 | 24 |
| docx | 17 | 5 | 1 | 2 | 25 |
| pptx | 12 | 3 | 1 | 1 | 17 |
| csv | 4 | 2 | 0 | 0 | 6 |

62 briefs are in English and 10 in Hungarian. The 13 briefs of the earlier
benchmark keep their ids and are marked `legacy: true`.

## Files

- `types.ts`: the `Scenario` and `Expectations` shapes, with what each check means.
- `scenarios.ts`: the library.
- `inputs.ts`: the attached files of the input-file and edit scenarios, built
  from specs with the engine's compilers (CSV as text), so they are small and
  reproducible.
- `checks.ts`: `checkScenario(scenario, bytes, ctx)` scores a produced file.
- `make-inputs.ts`: writes every brief and input file to a folder.
- `check.test.ts`: the library's shape, and each check against a right and a
  wrong file.

## Variants

- **full-data**: the brief gives every figure, name and date. Figures the file
  shows must come from the brief (`noInventedNumbers`; derived totals a correct
  file may show are listed in `allowNumbers`).
- **no-data**: the brief names the content but gives no facts. Each missing
  fact must be a visible `[[placeholder]]` (`minPlaceholders`), and no figure
  may be invented.
- **input-file**: a file is attached and the answer is a new file built from it.
- **edit**: a file is attached and the answer is that file, changed with an
  edit tool (`keepsInput`), with the old values gone (`absent`).

## Checks

All checks read the file's bytes: visible text (thousands separators and case
ignored, `a|b` for alternatives), headings and slide titles, slide count,
native chart parts, tables, workbook formulas, the functions they use, the
cached results they compute, a totals row, CSV header row and row count,
placeholders, invented figures, a table of contents, footnotes and tracked
changes. Page counts come from the caller's render. Hungarian briefs also need
Hungarian text in the file.

## Commands

```bash
pnpm build                                     # the engine packages
pnpm --filter office-scenarios test            # library shape and checks
node evals/scenarios/make-inputs.ts <dir>      # <dir>/briefs/<id>.txt and <dir>/inputs/<id>/<file>
```

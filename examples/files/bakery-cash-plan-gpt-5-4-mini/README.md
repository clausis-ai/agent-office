# Bakery cash plan

Excel workbook: [bakery-cash-plan-gpt-5-4-mini.xlsx](bakery-cash-plan-gpt-5-4-mini.xlsx)

Made by `openai/gpt-5.4-mini` through the extension on 2026-11-22; unedited. The model got the brief below as its only user message (in the fixture agent, examples/fixture-agent) and called `office__create_workbook` once. [spec.json](spec.json) is the tool input it sent; the file is that input run through the same tool again, because the eval sandbox is not kept.

## Brief

> Make an Excel workbook with a 6-month cash plan for a small bakery, January to June 2027. Opening cash 20,000 EUR. Revenue 15,000 EUR in January, growing 3% a month. Variable costs are 60% of revenue; rent is 4,000 EUR a month. Show closing cash for each month and a chart of it.

## Tool result

1 sheet (Cash Plan), 1 chart. 22 formulas, recalculated with LibreOffice; no formula errors.

Findings the tool returned:

- warning: `sheets[0].cells[17].formula` Formula hard-codes 1.03; put each in a labelled input cell and refer to it
- warning: `sheets[0].cells[18].formula` Formula hard-codes 1.03; put each in a labelled input cell and refer to it
- warning: `sheets[0].cells[19].formula` Formula hard-codes 1.03; put each in a labelled input cell and refer to it
- warning: `sheets[0].cells[20].formula` Formula hard-codes 1.03; put each in a labelled input cell and refer to it
- warning: `sheets[0].cells[21].formula` Formula hard-codes 1.03; put each in a labelled input cell and refer to it
- warning: `sheets[0].cells[23].formula` Formula hard-codes 0.6; put each in a labelled input cell and refer to it
- warning: `sheets[0].cells[24].formula` Formula hard-codes 0.6; put each in a labelled input cell and refer to it
- warning: `sheets[0].cells[25].formula` Formula hard-codes 0.6; put each in a labelled input cell and refer to it
- warning: `sheets[0].cells[26].formula` Formula hard-codes 0.6; put each in a labelled input cell and refer to it
- warning: `sheets[0].cells[27].formula` Formula hard-codes 0.6; put each in a labelled input cell and refer to it
- warning: `sheets[0].cells[28].formula` Formula hard-codes 0.6; put each in a labelled input cell and refer to it
- warning: `sheets[0].cells` Formulas read B3, B4, B6, C6, D6, E6 and 2 more but they have no role; mark them role "input"

## Known issues

- The two assumption cells use a euro format, so a 3% growth rate shows as "€0" and a 60% cost share as "€1".
- The monthly formulas type 1.03 and 0.6 instead of reading the assumption cells, so changing an assumption changes nothing. The tool flagged this (see the findings above); the model did not fix it.
- Labels in column A are cut off ("Variable costs (60% of rev", "Revenue growth per mont"): label cells outside tables do not widen their column.

## Preview

Rendered with LibreOffice at 100 dpi, every page. Excel, PowerPoint and Word may lay text out slightly differently.

![Bakery cash plan, preview 1](preview-1.png)

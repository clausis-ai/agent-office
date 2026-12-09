# Bakery cash plan

Excel workbook: [bakery-cash-plan.xlsx](bakery-cash-plan.xlsx)

Made by a model through the extension on 2026-11-22; unedited. The model got the brief below as its only user message (in the fixture agent, examples/fixture-agent) and called `office__create_workbook` 2 times (1 call(s) rejected by the spec checks, then fixed by the model). [spec.json](spec.json) is the tool input it sent; the file is that input run through the same tool again, because the eval sandbox is not kept.

## Brief

> Make an Excel workbook with a 6-month cash plan for a small bakery, January to June 2027. Opening cash 20,000 EUR. Revenue 15,000 EUR in January, growing 3% a month. Variable costs are 60% of revenue; rent is 4,000 EUR a month. Show closing cash for each month and a chart of it.

## Tool result

1 sheet (Cash Plan), 1 chart. 42 formulas, recalculated with LibreOffice; no formula errors.

## Known issues

- The opening cash formulas for February to June are green, the colour for links to other sheets, though they point to the same sheet.
- The model's first call was rejected by the spec checks; the second call made this file.

## Preview

Rendered with LibreOffice at 150 dpi, cropped to the content, every page. Excel, PowerPoint and Word may lay text out slightly differently.

![Bakery cash plan, preview 1](preview-1.png)

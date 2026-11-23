# Open invoices

CSV file: [open-invoices-claude-sonnet-4-6.csv](open-invoices-claude-sonnet-4-6.csv)

Made by `anthropic/claude-sonnet-4.6` through the extension on 2026-11-22; unedited. The model got the brief below as its only user message (in the fixture agent, examples/fixture-agent) and called `office__write_csv` once. [spec.json](spec.json) is the tool input it sent; the file is that input run through the same tool again, because the eval sandbox is not kept.

## Brief

> Give me a CSV file of these open invoices with columns number, customer, due date, amount: INV-101 Acme Ltd 2027-01-15 1200.50; INV-102 Birch & Co 2027-01-20 830; INV-103 =Cobalt GmbH 2027-02-01 4100.

## Tool result

3 rows plus a header row, 4 columns, delimiter ",". Header: "Number", "Customer", "Due Date", "Amount". It must match the column names the person gave, character for character (case, accents, spelling, order).

## Known issues

- The amount 1200.50 from the brief is written as 1200.5 (sent as a number, so the trailing zero is lost).
- "=Cobalt GmbH" shows with a leading apostrophe: the formula-injection guard working as designed.

## Preview

Rendered with LibreOffice at 100 dpi, the rows as a spreadsheet shows them on open. Excel, PowerPoint and Word may lay text out slightly differently.

![Open invoices, preview 1](preview-1.png)

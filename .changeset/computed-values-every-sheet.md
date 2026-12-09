---
"@vatsonai/office-tools": patch
---

`create_workbook` shows computed values for every sheet. Each sheet gets a share of a larger budget. A long sheet keeps its first rows and its total, closing and summary rows. Long time series show their first and last columns, and numbers show without float noise (`4920.87` instead of `4920.86516612882`). Before, the first sheets used up the budget, so the model never saw the P&L or the cash rows.

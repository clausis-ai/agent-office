---
"@vatsonai/office-edit": patch
---

`insert_rows` right under the last line of a block, or right above its total row, now adds the new rows to the block: the total (`SUM(B3:B6)` becomes `SUM(B3:B7)`), a table without a totals row, charts, conditional formats and defined names over the block take them in, as when the rows go in inside the block. A running sum over its own rows and merged cells keep their size. When no total or table is under the new rows, the result warns about every formula whose range stops just above them.

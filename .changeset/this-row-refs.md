---
"@vatsonai/office-compile": patch
"@vatsonai/office-spec": patch
---

Table formulas with `[@Col]` or `[@[Col name]]` are written in the form the file format stores, `Table[[#This Row],[Col]]`. Before, LibreOffice showed Err:507 in every row and every formula that read the column. Without LibreOffice, the built-in evaluator now computes these formulas too. `T[[Col]]` in a formula no longer counts as a placeholder, and `"[@x]"` inside quotes is no longer checked as a column name.

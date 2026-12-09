---
"@vatsonai/office-compile": patch
"@vatsonai/office-tools": patch
---

Formulas that return arrays (XLOOKUP, FILTER, UNIQUE, SORT, SEQUENCE and others) keep their cell's number format, and their computed results are written into the file. Before, these cells showed 0 in viewers that do not calculate and in the tool's computed values. When a formula spills into several cells (`SORT`, `UNIQUE`, `FILTER` as the outer function), the result says that Excel fills the neighbouring cells when it opens the file.

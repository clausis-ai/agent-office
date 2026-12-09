---
"@vatsonai/office-edit": minor
---

Three new workbook edit ops. `set_range` writes a block of values and formulas from a top-left cell in one op (24 months of figures no longer take 24 ops). `set_column_width` sets the width of a column or a range of columns. `delete_sheet` removes a sheet and the parts only it used; formulas elsewhere that read it show `#REF!` and names that pointed at it are removed, and the result says so. The last visible sheet cannot be deleted.

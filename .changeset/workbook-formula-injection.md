---
"@vatsonai/office-edit": patch
"@vatsonai/office-spec": patch
---

Formula injection: `edit_workbook` writes a `value` that starts with `=` as text, as `create_workbook` already did; only `formula` makes a formula. A formula with a `|` outside quotes (a link that starts another program) is refused when a workbook is made or edited.

---
"@vatsonai/office-read": minor
"@vatsonai/office-tools": minor
"@vatsonai/office-mcp": minor
"@vatsonai/ai-sdk-office": minor
"@vatsonai/eve-office": minor
---

Reading a reviewed Word file keeps the review. Tracked changes read as changes, `{+inserted+}` and `[-deleted-]`, never as already accepted. A line at the end says who made them. Comments read where they are anchored: `[Comment #3 by Ana (resolved) on "the text it marks": what it says; reply by Ben: ...]`. List items carry the number Word shows ("2.1", "(a)", "III."), worked out from the level text, start values, paragraph styles and list counters. Headings start with `#` marks. `readText(bytes, { changes: "accepted" })` reads the text as if every change were accepted.

Workbooks: numbers print as their number format shows them (`$2,321,202`, `(1,234.50)`, `1.5M`), not as the stored value. `readText(bytes, { cells: true })` and `read_text` with `formulas: true` show each value with its cell reference and each formula next to its result (`B6: =SUM(B2:B5) -> 1,200`). Shared formulas get their own references. Total rows are marked, and a total whose range stops short of the row above says which rows it leaves out.

Decks: a chart reads as one line with its type, title, categories and series values.

---
"@vatsonai/office-spec": minor
"@vatsonai/office-compile": minor
"@vatsonai/office-tools": patch
"@vatsonai/eve-office": patch
---

Documents:

- `"\n"` in any text is a line break, for address blocks, sender blocks and signatures.
- `titleStyle`:
  - `"block"` (the default) puts the title and subtitle at the top of page 1.
  - `"cover"` puts them on a title page of their own, with no header or footer.
  - `"none"` shows no title, for letters and memos.
- `header: false` on a table makes a layout table with no header row and no rules, for To/From blocks, parties and signatures.
- `widths` sets column widths in percent.
- Runs take `link` (a hyperlink) and `underline`.
- A top-level clause that is a short title over its sub-clauses ("6. General" over 6.1) is bold and stays on the same page as them.
- A document with a contents table no longer tells Word to update fields on open. The page numbers are already written in, and the prompt asked readers about fields "that may refer to other files".

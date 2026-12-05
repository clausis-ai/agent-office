---
"@vatsonai/office-mcp": patch
---

Reading a file through the `office://output/{filename}` resource now has the same 50 MiB cap as the tools: a larger file in the output folder is refused before it is read.

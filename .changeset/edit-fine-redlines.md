---
"@vatsonai/office-edit": minor
---

Finer replacements and redlines. `replace_text` changes only the part of a match that differs from the replacement, so text that stays keeps its own formatting ("8:00 am" in bold and plain to "5:00 am" keeps "5:00" bold). With `track`, the change grows to whole words: "30 days" to "14 days" marks "30" deleted and "14" inserted, not the whole phrase. `replace_paragraph` with plain text replaces only the words that change; with `track`, a reviewer sees only those words marked. A rewrite that keeps less than 40% of the words is still one replacement.

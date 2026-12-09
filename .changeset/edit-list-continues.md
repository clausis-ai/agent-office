---
"@vatsonai/office-edit": patch
---

`insert_blocks` with a list next to a list of the same kind (numbered or bullets) continues that list: same numbering, level and paragraph style, so a clause inserted after 3.3 becomes 3.4 instead of starting again at "a." or "1.". Lists numbered by their paragraph style are followed too. `restart: true` still starts a new list.

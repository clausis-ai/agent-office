---
"@vatsonai/office-spec": minor
---

The spec schemas now use zod 4 (^4.6.7) instead of zod 3. This fixes GHSA-mrhx-c7xc-m3w5 (CVE-2023-54404): zod before 4.6.6 can run out of memory while it validates an oversized array or record that has a size limit. There is no fix for zod 3.

Stored specs parse to the same result as before, defaults included.

Migration: if you build on the exported schemas (`WorkbookSpecSchema.extend(...)`, `.pick`, putting `DeckSpecSchema` inside your own `z.object`), use zod 4 in that code. A zod 3 schema cannot be mixed into a zod 4 one. `formatPath` now takes `PropertyKey[]`, the path type of zod 4 issues.

Error text: messages the spec sets itself (for example "Excel sheet names are at most 31 characters") are unchanged. zod's own messages now use zod 4 wording, for example "Invalid input: expected string, received undefined" in place of "Required", and 'Unrecognized key: "foo"' in place of "Unrecognized key(s) in object: 'foo'". If your code matches those strings, match the new text or the issue `code` instead.

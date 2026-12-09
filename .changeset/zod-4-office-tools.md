---
"@vatsonai/office-tools": minor
---

The tool input schemas (`createWorkbookInput`, `editWorkbookInput` and the rest) now use zod 4 (^4.6.7) instead of zod 3. This fixes GHSA-mrhx-c7xc-m3w5 (CVE-2023-54404): zod before 4.6.6 can run out of memory while it validates an oversized array or record that has a size limit. There is no fix for zod 3.

Migration: if you pass these schemas to your own framework, it needs to accept zod 4 schemas, or a Standard Schema. `editInput(plan, kind)` takes a zod 4 schema. Tool results and the findings a model reads are unchanged. A rejected input reports zod's own messages in zod 4 wording, for example "Invalid input: expected string, received number" in place of "Expected string, received number".

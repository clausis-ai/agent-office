---
"@vatsonai/ai-sdk-office": minor
---

The tool schemas now use zod 4 (^4.6.7) instead of zod 3. This fixes GHSA-mrhx-c7xc-m3w5 (CVE-2023-54404): zod before 4.6.6 can run out of memory while it validates an oversized array or record that has a size limit. There is no fix for zod 3.

Migration: `ai` 6 and 7 both accept zod 4 schemas, so `officeTools()` works as before. Your app can keep its own zod version. If your code takes the input schemas from these tools and composes them with zod 3 schemas, move that code to zod 4. Messages from zod itself, sent back to the model when an input is rejected, use zod 4 wording.

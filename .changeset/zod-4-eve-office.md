---
"@vatsonai/eve-office": minor
---

The extension's config schema and tool schemas now use zod 4 (^4.6.7) instead of zod 3. This fixes GHSA-mrhx-c7xc-m3w5 (CVE-2023-54404): zod before 4.6.6 can run out of memory while it validates an oversized array or record that has a size limit. There is no fix for zod 3.

Migration: agents mount the extension as before, and the config keys and defaults are unchanged (`locale`, `maxReadChars`, `markHidden`, `recalc`, `provenance`). If you read `configSchema` in your own code, treat it as a zod 4 schema.

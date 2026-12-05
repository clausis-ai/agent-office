---
"@vatsonai/office-style": minor
---

`StyleProfileSchema` and the other style schemas now use zod 4 (^4.6.7) instead of zod 3. This fixes GHSA-mrhx-c7xc-m3w5 (CVE-2023-54404): zod before 4.6.6 can run out of memory while it validates an oversized array or record that has a size limit. There is no fix for zod 3.

Migration: style profiles you saved still parse. If you compose these schemas in your own code, use zod 4 there.

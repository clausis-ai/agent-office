---
"@vatsonai/office-mcp": minor
---

The server now uses zod 4 (^4.6.7) instead of zod 3, and no longer depends on zod-to-json-schema: the JSON Schema in tools/list comes from zod's own `z.toJSONSchema`. This fixes GHSA-mrhx-c7xc-m3w5 (CVE-2023-54404): zod before 4.6.6 can run out of memory while it validates an oversized array or record that has a size limit. There is no fix for zod 3.

Migration: nothing to change for MCP clients. Input schemas are still JSON Schema draft-07 and every object still has `additionalProperties: false`. Shared parts are now written out in place instead of as `$ref` pointers into other properties, so each schema reads on its own. When a tool call fails validation, the error text uses zod 4 wording for zod's own messages.

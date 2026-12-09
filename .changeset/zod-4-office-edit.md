---
"@vatsonai/office-edit": minor
---

The edit plan schemas now use zod 4 (^4.6.7) instead of zod 3. This fixes GHSA-mrhx-c7xc-m3w5 (CVE-2023-54404): zod before 4.6.6 can run out of memory while it validates an oversized array or record that has a size limit. There is no fix for zod 3.

Migration: `WorkbookEditPlanSchema`, `DocumentEditPlanSchema` and `DeckEditPlanSchema` are zod 4 schemas, and `parsePlan` takes a zod 4 schema. If you extend or compose them, use zod 4 in that code. A plan that was valid before is valid now, with two exceptions in `track.date`. zod 4 refuses a time without seconds, such as `2020-01-01T06:15Z`: add the seconds (`2020-01-01T06:15:00Z`). It also refuses an offset without a colon or without minutes, such as `+0530` or `+05`: write it as `+05:30` or `+05:00`. Fix these before you upgrade; until then `editDocument` returns a failure and leaves the file as it was.

The failure text keeps its shape ("The edit plan is not valid: <path>: <message>"). Messages from zod itself use zod 4 wording, for example "Invalid input: expected string, received undefined" in place of "Required".

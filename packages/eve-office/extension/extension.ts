import { LocaleSchema } from "@vatsonai/office-spec";
import { defineExtension } from "eve/extension";
import { z } from "zod";

/**
 * Mount configuration. Every field is optional:
 *
 * - `locale`: BCP 47 tag used when a spec names none (workbook `locale`,
 *   deck and document `lang`). `write_csv` takes its own `locale` input.
 * - `maxReadChars`: longest text `read_text` returns.
 * - `markHidden`: `read_text` includes hidden sheets, rows, slides, text and
 *   comments, each marked as hidden. When false they are left out and only
 *   reported.
 * - `recalc`: "auto" fills formula results (LibreOffice when installed,
 *   otherwise IronCalc); "never" leaves them for Excel to compute on open.
 * - `provenance`: off by default. `true`, or `{ generator }`, writes
 *   machine-readable custom document properties (`AIGenerated`,
 *   `AIGenerator`, `AIGeneratedAt`, `DigitalSourceType`) into every .xlsx,
 *   .pptx and .docx the create tools make. Nothing shows in the document body.
 */
export const configSchema = z.object({
  locale: LocaleSchema.default("en-US"),
  maxReadChars: z.number().int().min(1_000).max(1_000_000).default(100_000),
  markHidden: z.boolean().default(true),
  recalc: z.enum(["auto", "never"]).default("auto"),
  provenance: z.union([z.boolean(), z.object({ generator: z.string().min(1).max(200).optional() }).strict()]).default(false),
});

export type OfficeConfig = z.output<typeof configSchema>;

export default defineExtension({ config: configSchema });

import { type ExportPdfToolOutput, EVE_WORDING, exportPdfInput, runExportPdf, exportPdfResultText, toolDescription } from "@vatsonai/office-tools";
import { defineTool, toolOutput } from "eve/tools";

import extension from "../extension";
import { hostFor } from "../lib/host";

export const inputSchema = exportPdfInput;

export default defineTool({
  description: toolDescription("export_pdf", EVE_WORDING),
  inputSchema,
  label: { start: ({ path }) => `Export ${path.split("/").pop()} to PDF` },
  async execute(input, ctx): Promise<ExportPdfToolOutput> {
    return runExportPdf(input, await hostFor(ctx), { locale: extension.config.locale });
  },
  toModelOutput(output) {
    return output.ok ? toolOutput.text(exportPdfResultText(output)) : toolOutput.errorText(exportPdfResultText(output));
  },
});

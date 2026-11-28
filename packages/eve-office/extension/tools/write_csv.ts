import { type CreateOutput, EVE_WORDING, writeCsvInput, runWriteCsv, createResultText, toolDescription } from "@vatsonai/office-tools";
import { defineTool, toolOutput } from "eve/tools";

import extension from "../extension";
import { hostFor } from "../lib/host";

export const inputSchema = writeCsvInput;

export default defineTool({
  description: toolDescription("write_csv", EVE_WORDING),
  inputSchema,
  label: { start: ({ filename }) => `Write CSV ${filename ?? ""}`.trim() },
  async execute(input, ctx): Promise<CreateOutput> {
    return runWriteCsv(input, await hostFor(ctx), { locale: extension.config.locale });
  },
  toModelOutput(output) {
    return output.ok ? toolOutput.text(createResultText(output)) : toolOutput.errorText(createResultText(output));
  },
});

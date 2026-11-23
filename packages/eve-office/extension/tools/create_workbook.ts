import { type CreateOutput, EVE_WORDING, createWorkbookInput, runCreateWorkbook, createResultText, toolDescription } from "@vatsonai/office-tools";
import { defineTool, toolOutput } from "eve/tools";

import { createOptions, hostFor } from "../lib/host";

export const inputSchema = createWorkbookInput;

export default defineTool({
  description: toolDescription("create_workbook", EVE_WORDING),
  inputSchema,
  label: { start: ({ filename }) => `Create workbook ${filename ?? ""}`.trim() },
  async execute(input, ctx): Promise<CreateOutput> {
    return runCreateWorkbook(input, await hostFor(ctx), createOptions());
  },
  toModelOutput(output) {
    return output.ok ? toolOutput.text(createResultText(output)) : toolOutput.errorText(createResultText(output));
  },
});

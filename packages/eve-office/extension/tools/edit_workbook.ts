import { type EditToolOutput, EVE_WORDING, editWorkbookInput, runEditWorkbook, editResultText, toolDescription } from "@vatsonai/office-tools";
import { defineTool, toolOutput } from "eve/tools";

import { hostFor } from "../lib/host";

export const inputSchema = editWorkbookInput;

export default defineTool({
  description: toolDescription("edit_workbook", EVE_WORDING),
  inputSchema,
  label: { start: ({ path }) => `Edit ${path.split("/").pop()}` },
  async execute(input, ctx): Promise<EditToolOutput> {
    return runEditWorkbook(input, await hostFor(ctx));
  },
  toModelOutput(output) {
    return output.ok ? toolOutput.text(editResultText(output)) : toolOutput.errorText(editResultText(output));
  },
});

import { type EditToolOutput, EVE_WORDING, editDocumentInput, runEditDocument, editResultText, toolDescription } from "@vatsonai/office-tools";
import { defineTool, toolOutput } from "eve/tools";

import { hostFor } from "../lib/host";

export const inputSchema = editDocumentInput;

export default defineTool({
  description: toolDescription("edit_document", EVE_WORDING),
  inputSchema,
  label: { start: ({ path }) => `Edit ${path.split("/").pop()}` },
  async execute(input, ctx): Promise<EditToolOutput> {
    return runEditDocument(input, await hostFor(ctx));
  },
  toModelOutput(output) {
    return output.ok ? toolOutput.text(editResultText(output)) : toolOutput.errorText(editResultText(output));
  },
});

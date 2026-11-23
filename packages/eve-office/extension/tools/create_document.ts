import { type CreateOutput, EVE_WORDING, createDocumentInput, runCreateDocument, createResultText, toolDescription } from "@vatsonai/office-tools";
import { defineTool, toolOutput } from "eve/tools";

import { createOptions, hostFor } from "../lib/host";

export const inputSchema = createDocumentInput;

export default defineTool({
  description: toolDescription("create_document", EVE_WORDING),
  inputSchema,
  label: { start: ({ filename }) => `Create document ${filename ?? ""}`.trim() },
  async execute(input, ctx): Promise<CreateOutput> {
    return runCreateDocument(input, await hostFor(ctx), createOptions());
  },
  toModelOutput(output) {
    return output.ok ? toolOutput.text(createResultText(output)) : toolOutput.errorText(createResultText(output));
  },
});

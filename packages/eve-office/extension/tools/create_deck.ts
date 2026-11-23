import { type CreateOutput, EVE_WORDING, createDeckInput, runCreateDeck, createResultText, toolDescription } from "@vatsonai/office-tools";
import { defineTool, toolOutput } from "eve/tools";

import { createOptions, hostFor } from "../lib/host";

export const inputSchema = createDeckInput;

export default defineTool({
  description: toolDescription("create_deck", EVE_WORDING),
  inputSchema,
  label: { start: ({ filename }) => `Create deck ${filename ?? ""}`.trim() },
  async execute(input, ctx): Promise<CreateOutput> {
    return runCreateDeck(input, await hostFor(ctx), createOptions());
  },
  toModelOutput(output) {
    return output.ok ? toolOutput.text(createResultText(output)) : toolOutput.errorText(createResultText(output));
  },
});

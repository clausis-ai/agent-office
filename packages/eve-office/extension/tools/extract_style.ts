import { type ExtractStyleOutput, EVE_WORDING, extractStyleInput, runExtractStyle, extractStyleResultText, toolDescription } from "@vatsonai/office-tools";
import { defineTool, toolOutput } from "eve/tools";

import { hostFor } from "../lib/host";

export const inputSchema = extractStyleInput;

export default defineTool({
  description: toolDescription("extract_style", EVE_WORDING),
  inputSchema,
  label: { start: ({ path }) => `Read the style of ${path.split("/").pop()}` },
  async execute(input, ctx): Promise<ExtractStyleOutput> {
    return runExtractStyle(input, await hostFor(ctx));
  },
  toModelOutput(output) {
    return output.ok ? toolOutput.text(extractStyleResultText(output)) : toolOutput.errorText(extractStyleResultText(output));
  },
});

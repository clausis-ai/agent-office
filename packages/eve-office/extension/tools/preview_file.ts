import { EVE_WORDING, previewFileInput, previewResultText, type PreviewToolOutput, runPreviewFile, toolDescription } from "@vatsonai/office-tools";
import { defineTool, toolOutput, toolOutputPart } from "eve/tools";

import { hostFor } from "../lib/host";

export const inputSchema = previewFileInput;

export default defineTool({
  description: toolDescription("preview_file", EVE_WORDING),
  inputSchema,
  label: { start: ({ path }) => `Preview ${path.split("/").pop()}` },
  async execute(input, ctx): Promise<PreviewToolOutput> {
    // Level 2 runs inside the sandbox, next to the file, when LibreOffice is installed there.
    return runPreviewFile(input, await hostFor(ctx));
  },
  toModelOutput(output) {
    const text = previewResultText(output);
    if (!output.ok) return toolOutput.errorText(text);
    if (!output.images.length) return toolOutput.text(text);
    return toolOutput.content([toolOutputPart.text(text), ...output.images.map((i) => toolOutputPart.file(i.base64, { mediaType: i.mediaType }))]);
  },
});

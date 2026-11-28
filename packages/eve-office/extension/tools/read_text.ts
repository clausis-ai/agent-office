import { EVE_WORDING, readResultText, readTextInput, type ReadTextOutput, runReadFile, toolDescription } from "@vatsonai/office-tools";
import { defineTool, toolOutput } from "eve/tools";
import { z } from "zod";

import extension from "../extension";
import { hostFor } from "../lib/host";

export const inputSchema = readTextInput.extend({
  path: z
    .string()
    .min(1)
    .max(1024)
    .describe("Sandbox path of the file, e.g. the path in an 'Attached file ...' label such as /workspace/.eve/attachments/<id>/report.docx"),
});

export default defineTool({
  description: toolDescription("read_text", EVE_WORDING),
  inputSchema,
  label: { start: ({ path }) => `Read ${path.split("/").pop()}` },
  async execute(input, ctx): Promise<ReadTextOutput> {
    const { maxReadChars, markHidden } = extension.config;
    return runReadFile(input, await hostFor(ctx), { maxReadChars, markHidden });
  },
  toModelOutput(output) {
    const text = output.ok ? readResultText(output.path, output) : readResultText(output.path, output);
    return output.ok ? toolOutput.text(text) : toolOutput.errorText(text);
  },
});

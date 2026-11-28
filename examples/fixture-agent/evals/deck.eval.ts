import { defineEval } from "eve/evals";

import { createdFile, readBack } from "./helpers";

export default defineEval({
  description: "create_deck writes a .pptx (pptxgenjs inside the agent bundle) and read_text reads it back.",
  async test(t) {
    await t.send("fixture: deck");
    t.succeeded();
    t.calledTool("office__create_deck", { output: createdFile("pptx"), count: 1 });
    t.calledTool("office__read_text", { output: readBack("pptx", "Quarterly business review", "Three key messages"), count: 1 });
  },
});

import { defineEval } from "eve/evals";

import { createdFile, readBack } from "./helpers";

export default defineEval({
  description: "create_workbook writes an .xlsx into the sandbox and read_text reads it back.",
  async test(t) {
    await t.send("fixture: workbook");
    t.succeeded();
    t.calledTool("office__create_workbook", { output: createdFile("xlsx"), count: 1 });
    t.calledTool("office__read_text", { output: readBack("xlsx", "Assumptions", "Plan"), count: 1 });
  },
});

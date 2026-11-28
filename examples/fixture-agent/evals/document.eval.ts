import { defineEval } from "eve/evals";

import { createdFile, readBack } from "./helpers";

export default defineEval({
  description: "create_document writes a .docx and read_text reads it back.",
  async test(t) {
    await t.send("fixture: document");
    t.succeeded();
    t.calledTool("office__create_document", { output: createdFile("docx"), count: 1 });
    t.calledTool("office__read_text", { output: readBack("docx", "Supplier review 2026"), count: 1 });
  },
});

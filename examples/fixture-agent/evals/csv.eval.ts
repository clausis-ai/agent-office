import { defineEval } from "eve/evals";

import { createdFile, readBack } from "./helpers";

export default defineEval({
  description: "write_csv writes a .csv with the formula guard and read_text reads it back.",
  async test(t) {
    await t.send("fixture: csv");
    t.succeeded();
    t.calledTool("office__write_csv", { output: createdFile("csv"), count: 1 });
    t.calledTool("office__read_text", { output: readBack("csv", "Rent", "'=HYPERLINK"), count: 1 });
  },
});

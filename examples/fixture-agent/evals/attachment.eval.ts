import { mkdtemp, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";

import { defineEval } from "eve/evals";

import { readBack } from "./helpers";

// Loaded at run time, not bundled into the eval: the compiler pulls in a native module.
const COMPILER = "@vatsonai/office-compile";
const DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";

export default defineEval({
  description: "A .docx attached to a user message is read with read_text from its sandbox path.",
  async test(t) {
    const { buildDocument } = (await import(COMPILER)) as typeof import("@vatsonai/office-compile");
    const doc = await buildDocument({
      title: "Attached memo",
      blocks: [{ kind: "paragraph", text: "The delivery date moves to 14 March." }],
    });
    if (!doc.ok) throw new Error(doc.feedback);
    const dir = await mkdtemp(join(tmpdir(), "office-fixture-"));
    try {
      const file = join(dir, "memo.docx");
      await writeFile(file, doc.bytes);
      const session = await t.session();
      await session.sendFile("fixture: attachment", file, DOCX);
      t.succeeded();
      t.calledTool("office__read_text", { output: readBack("docx", "Attached memo", "14 March"), count: 1 });
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  },
});

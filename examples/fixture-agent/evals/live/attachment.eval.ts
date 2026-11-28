import { mkdtemp, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";

import { defineEval } from "eve/evals";
import { includes } from "eve/evals/expect";

// Live attach-and-read: a .docx attached to a question reaches the model as a
// path label only; the model must read it with read_text to answer.
const COMPILER = "@vatsonai/office-compile";
const DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";

export default defineEval({
  description: "Live: the model reads an attached .docx with read_text and answers from it.",
  tags: ["live"],
  timeoutMs: 300_000,
  async test(t) {
    const { buildDocument } = (await import(COMPILER)) as typeof import("@vatsonai/office-compile");
    const doc = await buildDocument({
      title: "Delivery update",
      blocks: [
        { kind: "paragraph", text: "The supplier confirmed the order. The new delivery date is 14 March 2027." },
        { kind: "paragraph", text: "Contact: the purchasing team." },
      ],
    });
    if (!doc.ok) throw new Error(doc.feedback);
    const dir = await mkdtemp(join(tmpdir(), "office-live-"));
    try {
      const file = join(dir, "delivery-update.docx");
      await writeFile(file, doc.bytes);
      const session = await t.session();
      const turn = await session.sendFile("What delivery date does the attached document give?", file, DOCX);
      t.succeeded();
      t.calledTool("office__read_text", { count: (n) => n >= 1 });
      t.check(turn.reply, includes("14 March"));
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  },
});

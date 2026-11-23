import { defineEval } from "eve/evals";

import { createdFile } from "./helpers";

interface Preview {
  ok: boolean;
  level?: number;
  kind?: string;
  count?: number;
  outline?: string[];
  findings?: { severity: string }[];
  images?: { page: number; width: number }[];
}

export default defineEval({
  description: "preview_file runs in the eve runtime on a deck the agent made: level 1.5 in a sandbox without LibreOffice (slides drawn with resvg), outline per slide, no errors.",
  async test(t) {
    await t.send("fixture: preview");
    t.succeeded();
    t.calledTool("office__create_deck", { output: createdFile("pptx"), count: 1 });
    t.calledTool("office__preview_file", {
      output: (value: unknown) => {
        const out = value as Preview;
        return out.ok === true && out.kind === "pptx" && out.level === 1.5 && out.images?.length === 2 && out.count === 10 && out.outline?.[0]?.startsWith("Slide 1:") === true && !out.findings?.some((f) => f.severity === "error");
      },
      count: 1,
    });
  },
});

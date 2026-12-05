// Copies the pictures the site shows from the repository (docs/assets and
// examples/files) into public/media, so they have one source. public/media is
// not committed. Runs before dev, build and typecheck.

import { cpSync, existsSync, mkdirSync, readdirSync, rmSync } from "node:fs";
import { join } from "node:path";
import { fileURLToPath } from "node:url";

const app = fileURLToPath(new URL("..", import.meta.url));
const repo = join(app, "../..");
const out = join(app, "public/media");

rmSync(out, { recursive: true, force: true });
mkdirSync(out, { recursive: true });

for (const dir of ["samples", "style", "logo"]) {
  cpSync(join(repo, "docs/assets", dir), join(out, dir), { recursive: true, filter: (src) => !src.includes("/files") });
}
cpSync(join(repo, "docs/diagrams"), join(out, "diagrams"), { recursive: true, filter: (src) => !src.includes("/src") && !src.endsWith(".excalidraw") });

// Example files made from hand-written specs (not the model-made ones).
const EXAMPLES = ["budget-vs-actual", "cash-flow-plan", "board-update", "quarterly-update", "expense-policy", "meeting-minutes", "invoice-list"];
mkdirSync(join(out, "examples"), { recursive: true });
for (const slug of EXAMPLES) {
  const dir = join(repo, "examples/files", slug);
  if (!existsSync(dir)) throw new Error("missing example " + dir);
  for (const name of readdirSync(dir)) {
    if (/^preview-\d+\.png$/.test(name)) cpSync(join(dir, name), join(out, "examples", slug + "-" + name.replace("preview-", "")));
  }
}
console.log("copied pictures to public/media");

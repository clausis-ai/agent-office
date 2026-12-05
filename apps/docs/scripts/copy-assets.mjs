// Copies the pictures the site shows from the repository (docs/assets and
// examples/files) into public/media, so they have one source. public/media is
// not committed. Runs before dev, build and typecheck.

import { cpSync, existsSync, mkdirSync, readdirSync, rmSync } from "node:fs";
import { join, relative, sep } from "node:path";
import { fileURLToPath } from "node:url";

const app = fileURLToPath(new URL("..", import.meta.url));
const repo = join(app, "../..");
const out = join(app, "public/media");

/** Copies a folder, leaving out what `skip` matches; paths are relative to `from`, so the checkout's own path never matches. */
const copyDir = (from, to, skip) =>
  cpSync(from, to, { recursive: true, filter: (src) => !skip(relative(from, src).split(sep).join("/")) });

rmSync(out, { recursive: true, force: true });
mkdirSync(out, { recursive: true });

for (const dir of ["samples", "style", "logo"]) {
  copyDir(join(repo, "docs/assets", dir), join(out, dir), (rel) => rel.split("/").includes("files"));
}
copyDir(join(repo, "docs/diagrams"), join(out, "diagrams"), (rel) => rel.split("/").includes("src") || rel.endsWith(".excalidraw"));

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

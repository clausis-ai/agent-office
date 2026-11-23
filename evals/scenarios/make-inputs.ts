// Writes the scenario input files and one brief per scenario to a folder:
//   node evals/scenarios/make-inputs.ts <dir>
// <dir>/inputs/<scenario id>/<filename> and <dir>/briefs/<scenario id>.txt.
// Needs the engine packages built (`pnpm build`).

import { mkdir, writeFile } from "node:fs/promises";
import { join, resolve } from "node:path";

import { buildInput, INPUTS } from "./inputs.ts";
import { SCENARIOS } from "./scenarios.ts";

const out = resolve(process.argv[2] ?? "scenario-files");
const built = new Map<string, Uint8Array>();
for (const s of SCENARIOS) {
  await mkdir(join(out, "briefs"), { recursive: true });
  await writeFile(join(out, "briefs", `${s.id}.txt`), `${s.brief}\n`);
  if (!s.input) continue;
  const source = INPUTS[s.input]!;
  const bytes = built.get(s.input) ?? (await buildInput(source));
  built.set(s.input, bytes);
  await mkdir(join(out, "inputs", s.id), { recursive: true });
  await writeFile(join(out, "inputs", s.id, source.filename), bytes);
}
console.log(`${SCENARIOS.length} briefs and ${SCENARIOS.filter((s) => s.input).length} input files in ${out}`);

import { execFile } from "node:child_process";
import { fileURLToPath } from "node:url";
import { promisify } from "node:util";

import { describe, expect, it } from "vitest";

// Mounts the extension in examples/fixture-agent (eve 1.5.0) and drives it with
// a scripted model: no provider, no network. eve needs Node 24 or newer.
const run = promisify(execFile);
const agent = fileURLToPath(new URL("../../../examples/fixture-agent/", import.meta.url));
const eve = `${agent}node_modules/.bin/eve`;
const nodeMajor = Number(process.versions.node.split(".")[0]);
// vitest sets NODE_ENV=test, and under it eve replaces the agent's own model (here the scripted one) with a stock mock, so drop it.
const { NODE_ENV: _nodeEnv, ...parentEnv } = process.env;
const env = { ...parentEnv, FIXTURE_MODEL: "", EVE_TELEMETRY_DISABLED: "1" };

describe.skipIf(nodeMajor < 24)("fixture agent", () => {
  it("lists the eleven office tools and the skill under the mount prefix", async () => {
    const { stdout } = await run(eve, ["info", "--json"], { cwd: agent, env, maxBuffer: 64 * 1024 * 1024 });
    const info = JSON.parse(stdout.slice(stdout.indexOf("{"))) as { tools: string[]; skills: string[]; diagnostics: { errors: number } };
    expect(info.diagnostics.errors).toBe(0);
    expect(info.tools.filter((t) => t.startsWith("office__")).sort()).toEqual([
      "office__create_deck",
      "office__create_document",
      "office__create_workbook",
      "office__edit_deck",
      "office__edit_document",
      "office__edit_workbook",
      "office__export_pdf",
      "office__extract_style",
      "office__preview_file",
      "office__read_text",
      "office__write_csv",
    ]);
    expect(info.skills).toContain("office__office-files");
  });

  it("creates each file type and reads it back, previews a deck through the eve runtime, reads an attachment, and tests the live fact checks (eve eval, scripted model)", async () => {
    const { stdout } = await run(eve, ["eval", "--json", "--exclude-tag", "live"], { cwd: agent, env, maxBuffer: 256 * 1024 * 1024, timeout: 540_000 });
    const report = JSON.parse(stdout.slice(stdout.indexOf("\n{") + 1)) as { passed: number; failed: number; errored: number };
    expect(report).toMatchObject({ passed: 7, failed: 0, errored: 0 });
  });
});

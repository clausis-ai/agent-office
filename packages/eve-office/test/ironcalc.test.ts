import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";

import { EXAMPLE_WORKBOOK_SPEC } from "@vatsonai/office-spec";
import { afterAll, beforeAll, expect, it, vi } from "vitest";

import extension from "../extension/extension";
import createWorkbook from "../extension/tools/create_workbook";
import { fakeContext, fakeSandbox } from "./helpers";

// No LibreOffice here, as on a serverless host: IronCalc fills the formula results.
vi.mock("@vatsonai/office-render", async (importOriginal) => ({
  ...(await importOriginal<typeof import("@vatsonai/office-render")>()),
  findOfficeTools: () => null,
}));

// Run from a directory with no node_modules, and without the NODE_PATH that
// package-manager bin shims set, so only the package's own location can
// resolve IronCalc for the evaluation child process.
const cwd = process.cwd();
const nodePath = process.env.NODE_PATH;
const empty = mkdtempSync(join(tmpdir(), "office-cwd-"));
beforeAll(() => {
  process.chdir(empty);
  delete process.env.NODE_PATH;
});
afterAll(() => {
  process.chdir(cwd);
  if (nodePath !== undefined) process.env.NODE_PATH = nodePath;
  rmSync(empty, { recursive: true, force: true });
});

it("fills formula results with IronCalc, resolved from the package and not from the working directory", async () => {
  extension({});
  const tool = createWorkbook as unknown as { execute: (i: unknown, c: never) => Promise<{ ok: boolean; summary: string }> };
  const out = await tool.execute({ spec: EXAMPLE_WORKBOOK_SPEC }, fakeContext(fakeSandbox()));
  expect(out.ok).toBe(true);
  expect(out.summary).toContain("results filled by IronCalc");
});

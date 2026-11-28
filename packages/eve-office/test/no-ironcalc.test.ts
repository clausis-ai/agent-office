import { validatePackage } from "@vatsonai/office-render";
import { EXAMPLE_WORKBOOK_SPEC } from "@vatsonai/office-spec";
import { expect, it, vi } from "vitest";

import extension from "../extension/extension";
import createWorkbook from "../extension/tools/create_workbook";
import { fakeContext, fakeSandbox } from "./helpers";

// Neither LibreOffice nor IronCalc: @ironcalc/nodejs 0.7.1 has no build for
// musl (Alpine), so loading it throws there. The tool must still make the file.
vi.mock("@vatsonai/office-render", async (importOriginal) => ({
  ...(await importOriginal<typeof import("@vatsonai/office-render")>()),
  findOfficeTools: () => null,
}));
vi.mock("@ironcalc/nodejs", () => {
  throw new Error("Cannot find native binding (simulated musl host)");
});

it("degrades to a valid workbook whose results Excel computes on open", async () => {
  extension({});
  const sandbox = fakeSandbox();
  const tool = createWorkbook as unknown as { execute: (i: unknown, c: never) => Promise<{ ok: boolean; summary: string; file: { path: string } }> };
  const out = await tool.execute({ spec: EXAMPLE_WORKBOOK_SPEC }, fakeContext(sandbox));
  expect(out.ok).toBe(true);
  expect(out.summary).toContain("results were not computed here, Excel computes them on open");
  const report = await validatePackage(sandbox.files.get(out.file.path)!, "xlsx");
  expect(report.issues).toEqual([]);
});

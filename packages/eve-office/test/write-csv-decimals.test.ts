import { beforeEach, expect, it } from "vitest";

import extension from "../extension/extension";
import writeCsv, { inputSchema } from "../extension/tools/write_csv";
import { fakeContext, fakeSandbox, type FakeSandbox } from "./helpers";

type Tool = { execute: (input: never, ctx: never) => Promise<unknown> };

let sandbox: FakeSandbox;
beforeEach(() => {
  sandbox = fakeSandbox();
  extension({});
});

it("write_csv keeps 1200.50 with decimals, and a signed amount given as text", async () => {
  // The open-invoices gallery brief: the model sent 1200.50 as a number and the file said 1200.5.
  const input = inputSchema.parse({ header: ["Invoice", "Amount", "Credit"], rows: [["INV-1", 1200.5, "-75.50"], ["INV-2", 830, null]], decimals: [null, 2] });
  await (writeCsv as unknown as Tool).execute(input as never, fakeContext(sandbox) as never);
  const text = new TextDecoder("utf-8", { ignoreBOM: true }).decode(sandbox.files.get("/workspace/office/data.csv"));
  expect(text).toBe("Invoice,Amount,Credit\r\nINV-1,1200.50,-75.50\r\nINV-2,830.00,\r\n");
  expect(inputSchema.safeParse({ rows: [], decimals: "column" }).success).toBe(true);
  expect(inputSchema.safeParse({ rows: [], decimals: [11] }).success).toBe(false);
});

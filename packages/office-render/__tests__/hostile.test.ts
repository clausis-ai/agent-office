import { describe, expect, it } from "vitest";
import { hostileCases } from "../../../test-fixtures/hostile";
import { previewFile, validatePackage } from "../src";

// Hostile input: validatePackage reports a problem (never throws) and
// previewFile either previews the file or throws an Error with a clear
// message, both within bounded time and memory. Entities are never expanded.

const LIMIT_MS = 10_000;
const LIMIT_RSS = 600 * 1024 * 1024;

async function bounded<T>(run: () => Promise<T>): Promise<{ value: T | null; error: unknown }> {
  const before = process.memoryUsage().rss;
  const t0 = Date.now();
  let value: T | null = null;
  let error: unknown = null;
  try {
    value = await run();
  } catch (e) {
    error = e;
  }
  expect(Date.now() - t0).toBeLessThan(LIMIT_MS);
  expect(process.memoryUsage().rss - before).toBeLessThan(LIMIT_RSS);
  return { value, error };
}

describe("validatePackage on hostile input", () => {
  for (const c of hostileCases()) {
    it(c.name, async () => {
      const { value, error } = await bounded(() => validatePackage(c.bytes));
      expect(error).toBeNull();
      if (c.expect === "error") expect(value!.ok).toBe(false);
      for (const i of value!.issues) expect(i.detail ?? "").not.toMatch(/root:|nobody:/);
    }, 30_000);
  }
});

describe("previewFile on hostile input", () => {
  for (const c of hostileCases()) {
    it(c.name, async () => {
      const { value, error } = await bounded(() => previewFile(c.bytes, { draw: false }));
      if (error) {
        expect(error).toBeInstanceOf(Error);
        expect((error as Error).message.length).toBeGreaterThan(10);
        expect((error as Error).message).not.toMatch(/^(?:Cannot read|undefined|null)/);
      } else {
        expect(JSON.stringify(value)).not.toMatch(/root:|nobody:/);
      }
      if (c.expect === "error") expect(error, "should be refused").not.toBeNull();
    }, 30_000);
  }
});

import { describe, expect, it } from "vitest";
import { hostileCases } from "../../../test-fixtures/hostile";
import { OfficeReadError, readText } from "../src";

// Hostile input: readText either reads the file or throws an OfficeReadError
// with a clear message, never another error, within bounded time and memory.
// External entities are never fetched or expanded.

const LIMIT_MS = 10_000;

describe("readText on hostile input", () => {
  for (const c of hostileCases()) {
    it(c.name, async () => {
      const before = process.memoryUsage().rss;
      const t0 = Date.now();
      let result: Awaited<ReturnType<typeof readText>> | null = null;
      let error: unknown = null;
      try {
        result = await readText(c.bytes);
      } catch (e) {
        error = e;
      }
      expect(Date.now() - t0).toBeLessThan(LIMIT_MS);
      expect(process.memoryUsage().rss - before).toBeLessThan(600 * 1024 * 1024);
      if (c.expect === "error") {
        expect(error, "should be refused").toBeInstanceOf(OfficeReadError);
        expect((error as OfficeReadError).message.length).toBeGreaterThan(10);
      } else {
        if (error) expect(error).toBeInstanceOf(OfficeReadError);
        if (result) {
          expect(result.text).not.toMatch(/root:|nobody:/);
          expect(result.text.length).toBeLessThanOrEqual(100_000 + 64);
        }
      }
    }, 30_000);
  }

  it("reads the text of a macro-enabled workbook", async () => {
    const c = hostileCases().find((h) => h.name.startsWith("macro"))!;
    expect((await readText(c.bytes)).text).toContain("macro book");
  });
});

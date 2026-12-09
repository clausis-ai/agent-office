import { describe, expect, it } from "vitest";
import { formatPath } from "../src/index";

describe("formatPath", () => {
  it("writes keys with dots and indexes in brackets", () => {
    expect(formatPath([])).toBe("(root)");
    expect(formatPath(["title"])).toBe("title");
    expect(formatPath(["sheets", 0, "cells", 4, "formula"])).toBe("sheets[0].cells[4].formula");
  });

  it("writes a symbol key by its description instead of throwing", () => {
    expect(formatPath(["sheets", 0, Symbol("field")])).toBe("sheets[0].Symbol(field)");
  });
});

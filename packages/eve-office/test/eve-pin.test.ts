import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";

// eve-office builds against the oldest eve it supports, so 1.x agents accept
// the package. Dependabot's eve pull request moves this pin; this test stops it.
const pkg = JSON.parse(readFileSync(new URL("../package.json", import.meta.url), "utf8")) as {
  devDependencies: Record<string, string>;
  peerDependencies: Record<string, string>;
};

describe("eve pin", () => {
  it("builds against eve 1.0.0, the lowest version the peer range accepts", () => {
    expect(pkg.devDependencies.eve).toBe("1.0.0");
    expect(pkg.peerDependencies.eve).toBe(">=1.0.0 <2");
  });
});

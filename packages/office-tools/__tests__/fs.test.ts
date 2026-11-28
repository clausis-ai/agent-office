import { mkdirSync, mkdtempSync, readFileSync, symlinkSync, writeFileSync, lstatSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { beforeAll, describe, expect, it } from "vitest";

import { decodeBase64, PathNotAllowedError, readFileCapped, resolveAllowedFile, writeIntoDir } from "../src/fs";

let root: string;
let allowed: string;
let outside: string;
beforeAll(() => {
  root = mkdtempSync(join(tmpdir(), "office-tools-fs-"));
  allowed = join(root, "allowed");
  outside = join(root, "outside");
  mkdirSync(join(allowed, "sub"), { recursive: true });
  mkdirSync(outside);
  writeFileSync(join(allowed, "sub", "a.csv"), "a,b\n");
  writeFileSync(join(outside, "secret.csv"), "x\n");
  symlinkSync(join(outside, "secret.csv"), join(allowed, "link.csv"));
  symlinkSync(outside, join(allowed, "dirlink"));
});

describe("resolveAllowedFile", () => {
  it("allows a file inside a root, by absolute or relative path", async () => {
    await expect(resolveAllowedFile(join(allowed, "sub", "a.csv"), [allowed])).resolves.toMatch(/a\.csv$/);
    await expect(resolveAllowedFile("sub/a.csv", ["."], allowed)).resolves.toMatch(/a\.csv$/);
  });

  it("rejects traversal, symlink escapes, folders, missing files and NUL", async () => {
    await expect(resolveAllowedFile(join(allowed, "..", "outside", "secret.csv"), [allowed])).rejects.toThrow(PathNotAllowedError);
    await expect(resolveAllowedFile("../outside/secret.csv", ["."], allowed)).rejects.toThrow(/outside the folders/);
    await expect(resolveAllowedFile(join(allowed, "link.csv"), [allowed])).rejects.toThrow(/leads outside/);
    await expect(resolveAllowedFile(join(allowed, "dirlink", "secret.csv"), [allowed])).rejects.toThrow(/leads outside/);
    await expect(resolveAllowedFile(join(allowed, "sub"), [allowed])).rejects.toThrow(/not a file/);
    await expect(resolveAllowedFile(join(allowed, "nope.csv"), [allowed])).rejects.toThrow(/No file/);
    await expect(resolveAllowedFile(`${allowed}/a\0.csv`, [allowed])).rejects.toThrow(/NUL/);
    await expect(resolveAllowedFile(join(outside, "secret.csv"), [join(root, "missing")])).rejects.toThrow(PathNotAllowedError);
  });
});

describe("writeIntoDir", () => {
  it("creates the folder, replaces a planted symlink instead of following it, and refuses unsafe names", async () => {
    const out = join(root, "out");
    const path = await writeIntoDir(out, "plan.csv", new TextEncoder().encode("1\n"));
    expect(readFileSync(path, "utf8")).toBe("1\n");
    symlinkSync(join(outside, "secret.csv"), join(out, "evil.csv"));
    await writeIntoDir(out, "evil.csv", new TextEncoder().encode("2\n"));
    expect(readFileSync(join(outside, "secret.csv"), "utf8")).toBe("x\n");
    expect(lstatSync(join(out, "evil.csv")).isSymbolicLink()).toBe(false);
    await expect(writeIntoDir(out, "../x.csv", new Uint8Array())).rejects.toThrow(/Unsafe/);
    await expect(writeIntoDir(out, ".hidden", new Uint8Array())).rejects.toThrow(/Unsafe/);
  });
});

describe("caps", () => {
  it("readFileCapped refuses a file over the cap", async () => {
    expect(await readFileCapped(join(allowed, "sub", "a.csv"), 2)).toBe("too_large");
    expect(await readFileCapped(join(allowed, "sub", "a.csv"))).toHaveLength(4);
  });

  it("decodeBase64 checks size and alphabet", () => {
    expect(decodeBase64(Buffer.from("hello").toString("base64"))).toEqual(new TextEncoder().encode("hello"));
    expect(decodeBase64("data:text/csv;base64," + Buffer.from("a,b").toString("base64"))).toEqual(new TextEncoder().encode("a,b"));
    expect(decodeBase64("A".repeat(400), 100)).toBe("too_large");
    expect(decodeBase64("not base64!")).toBe("invalid");
  });
});

// Local-disk helpers for hosts that hand files over through a folder (MCP,
// AI SDK with `outDir`): write a made file without following a planted
// symlink, and read a file only when it sits inside an allowed folder.

import { randomBytes } from "node:crypto";
import { mkdir, open, realpath, rename, rm, stat, writeFile } from "node:fs/promises";
import { isAbsolute, join, relative, resolve, sep } from "node:path";

import { MAX_READ_BYTES } from "./files";

/**
 * Writes `bytes` to `<dir>/<filename>` (creating `dir`), replacing a file of
 * the same name. The bytes go to a temporary file first and are renamed into
 * place, so a symlink at the target is replaced, never followed. `filename`
 * must already be safe (see `safeFilename`). Returns the absolute path.
 */
export async function writeIntoDir(dir: string, filename: string, bytes: Uint8Array): Promise<string> {
  if (filename !== filename.split(/[\\/]/).pop() || filename.startsWith(".")) throw new Error(`Unsafe file name: ${filename}`);
  await mkdir(dir, { recursive: true });
  const base = await realpath(dir);
  const target = join(base, filename);
  const temp = join(base, `.${filename}.${randomBytes(6).toString("hex")}.tmp`);
  try {
    await writeFile(temp, bytes, { flag: "wx", mode: 0o644 });
    await rename(temp, target);
  } catch (error) {
    await rm(temp, { force: true });
    throw error;
  }
  return target;
}

export class PathNotAllowedError extends Error {
  constructor(message: string) {
    super(message);
    this.name = "PathNotAllowedError";
  }
}

function inside(root: string, path: string): boolean {
  const rel = relative(root, path);
  return rel === "" || (!rel.startsWith(`..${sep}`) && rel !== ".." && !isAbsolute(rel));
}

/**
 * Resolves `path` (relative paths against `base`) and returns its real path
 * when, after following every symlink, it is a regular file inside one of
 * `roots`. Throws {@link PathNotAllowedError} otherwise. Roots that do not
 * exist are skipped.
 */
export async function resolveAllowedFile(path: string, roots: readonly string[], base = process.cwd()): Promise<string> {
  if (path.includes("\0")) throw new PathNotAllowedError("The path has a NUL character.");
  const asked = resolve(base, path);
  const realRoots: string[] = [];
  for (const root of roots) {
    try {
      realRoots.push(await realpath(resolve(base, root)));
    } catch {
      // A root that does not exist (yet) allows nothing.
    }
  }
  // Check the path as written first, so `../` tricks fail even when the target does not exist.
  if (!roots.some((root) => inside(resolve(base, root), asked)) && !realRoots.some((root) => inside(root, asked))) {
    throw new PathNotAllowedError(`${path} is outside the folders this server may read.`);
  }
  let real: string;
  try {
    real = await realpath(asked);
  } catch {
    throw new PathNotAllowedError(`No file at ${path}.`);
  }
  if (!realRoots.some((root) => inside(root, real))) {
    throw new PathNotAllowedError(`${path} leads outside the folders this server may read.`);
  }
  const info = await stat(real);
  if (!info.isFile()) throw new PathNotAllowedError(`${path} is not a file.`);
  return real;
}

/** Reads a file of at most `maxBytes` (default 50 MiB), or returns "too_large" without reading it whole. */
export async function readFileCapped(path: string, maxBytes = MAX_READ_BYTES): Promise<Uint8Array | "too_large"> {
  const handle = await open(path, "r");
  try {
    const { size } = await handle.stat();
    if (size > maxBytes) return "too_large";
    const out = new Uint8Array(size);
    let at = 0;
    while (at < size) {
      const { bytesRead } = await handle.read(out, at, size - at, at);
      if (bytesRead === 0) break;
      at += bytesRead;
    }
    return at === size ? out : out.subarray(0, at);
  } finally {
    await handle.close();
  }
}

/** Decodes base64 file content, refusing input that would decode to more than `maxBytes`. */
export function decodeBase64(data: string, maxBytes = MAX_READ_BYTES): Uint8Array | "too_large" | "invalid" {
  const clean = data.replace(/^data:[^,]*;base64,/, "").replace(/\s+/g, "");
  if (Math.floor((clean.length * 3) / 4) > maxBytes + 3) return "too_large";
  if (!/^[A-Za-z0-9+/_-]*={0,2}$/.test(clean)) return "invalid";
  const bytes = Buffer.from(clean, "base64");
  if (bytes.length > maxBytes) return "too_large";
  return new Uint8Array(bytes.buffer, bytes.byteOffset, bytes.length);
}

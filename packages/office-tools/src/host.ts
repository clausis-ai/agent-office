// Where the tools read input files and put the files they make. Each host
// (eve, MCP, AI SDK) gives one ToolHost; the tool logic never touches a file
// system itself.

import type { PreviewRunner } from "@vatsonai/office-render";

import { assertOutputSize, MEDIA_TYPES, type OutputKind } from "./files";
import { PathNotAllowedError, readFileCapped, resolveAllowedFile, writeIntoDir } from "./fs";

export interface ToolHost {
  /**
   * Reads a file the model names by path: an attachment, a template, an image,
   * a CSV, or a file a tool made. Returns null when there is none and
   * "too_large" past `maxBytes`. May throw an Error whose message the model
   * sees (for example, a path outside the allowed folders).
   */
  read(path: string, maxBytes: number): Promise<Uint8Array | null | "too_large">;
  /** Saves a made file under `filename` and returns where it is: a path or URL the person or the app can open. */
  save(filename: string, bytes: Uint8Array, kind: OutputKind): Promise<string>;
  /**
   * Writes bytes over the file at `path` (an edit with `inPlace`, and its
   * backup) and returns its location. Hosts without it refuse `inPlace`.
   */
  write?(path: string, bytes: Uint8Array): Promise<string>;
  /** The location of a path, as `save` and `write` report it. */
  resolve?(path: string): string;
  /** Runs LibreOffice next to the files, for level 2 previews and PDF export (eve sandboxes). */
  runner?: PreviewRunner;
  /** Runs LibreOffice on this machine for level 2 previews. It gets the file's bytes, never a path. */
  localRunner?: PreviewRunner;
}

/** A file a tool saved: where it is, and what it is. */
export interface SavedFile {
  /** Where the file is: an absolute path, or a URL or id the host returned; empty when the host gave none. */
  path: string;
  filename: string;
  mediaType: string;
  size: number;
}

/** Saves through the host and describes the result. */
export async function saveFile(host: ToolHost, filename: string, kind: OutputKind, bytes: Uint8Array): Promise<SavedFile> {
  assertOutputSize(kind, bytes);
  const path = await host.save(filename, bytes, kind);
  return { path, filename, mediaType: MEDIA_TYPES[kind], size: bytes.length };
}

const sizeText = (bytes: number) => (bytes % 1048576 === 0 ? `${bytes / 1048576} MiB` : `${bytes} bytes`);

/** Reads through the host, with the error text the model sees for a missing, oversized or refused file. */
export async function readInput(host: ToolHost, path: string, maxBytes: number, what = "file"): Promise<{ ok: true; bytes: Uint8Array } | { ok: false; error: string }> {
  let bytes: Uint8Array | null | "too_large";
  try {
    bytes = await host.read(path, maxBytes);
  } catch (error) {
    return { ok: false, error: error instanceof Error ? error.message : String(error) };
  }
  if (bytes === null) return { ok: false, error: `No ${what} at ${path}.` };
  if (bytes === "too_large") return { ok: false, error: `The ${what} is larger than ${sizeText(maxBytes)}.` };
  return { ok: true, bytes };
}

/** The part of a sandbox handle the tools use (an eve sandbox has more). */
export interface Sandbox {
  readFile(options: { path: string }): PromiseLike<ReadableStream<Uint8Array> | null>;
  writeBinaryFile(options: { path: string; content: Uint8Array }): PromiseLike<void>;
  resolvePath(path: string): string;
}

/**
 * Reads a sandbox file into memory, stopping once it passes `maxBytes` so a
 * huge file is never held whole. Returns null when the file does not exist.
 */
export async function readStreamCapped(stream: ReadableStream<Uint8Array> | null, maxBytes: number): Promise<Uint8Array | null | "too_large"> {
  if (!stream) return null;
  const reader = stream.getReader();
  const chunks: Uint8Array[] = [];
  let size = 0;
  try {
    for (;;) {
      const { done, value } = await reader.read();
      if (done) break;
      size += value.byteLength;
      if (size > maxBytes) {
        await reader.cancel().catch(() => undefined);
        return "too_large";
      }
      chunks.push(value);
    }
  } finally {
    reader.releaseLock();
  }
  const out = new Uint8Array(size);
  let at = 0;
  for (const c of chunks) {
    out.set(c, at);
    at += c.byteLength;
  }
  return out;
}

/** Has the parts of a sandbox handle level 2 previews and PDF export need. */
function canRun(sandbox: unknown): sandbox is PreviewRunner {
  const s = sandbox as Record<string, unknown>;
  return typeof s.run === "function" && typeof s.readBinaryFile === "function" && typeof s.writeBinaryFile === "function";
}

/** A host over a sandbox: made files go to `<outputDir>/<filename>` (default `office/`). */
export function sandboxHost(sandbox: Sandbox, options: { outputDir?: string } = {}): ToolHost {
  const dir = options.outputDir ?? "office";
  return {
    read: async (path, maxBytes) => readStreamCapped(await sandbox.readFile({ path }), maxBytes),
    save: async (filename, bytes) => {
      const relative = dir ? `${dir}/${filename}` : filename;
      await sandbox.writeBinaryFile({ path: relative, content: bytes });
      return sandbox.resolvePath(relative);
    },
    write: async (path, bytes) => {
      await sandbox.writeBinaryFile({ path, content: bytes });
      return sandbox.resolvePath(path);
    },
    resolve: (path) => sandbox.resolvePath(path),
    ...(canRun(sandbox) ? { runner: sandbox } : {}),
  };
}

export interface FolderHostOptions {
  /** Folder made files are written to (created when missing). */
  outDir: string;
  /** Folders input files may be read from; `outDir` is always allowed. */
  allowDirs?: readonly string[];
  /** What relative paths resolve against. Default `process.cwd()`. */
  cwd?: string;
  /** Use LibreOffice on this machine, when installed, for level 2 previews. Default false. */
  localRender?: boolean;
}

/** A runner on this machine that loads the render package only when a preview needs it. */
function lazyHostRunner(): PreviewRunner {
  let runner: Promise<PreviewRunner> | undefined;
  const get = () => {
    runner ??= import("@vatsonai/office-render").then((m) => m.hostRunner());
    return runner;
  };
  return {
    run: async (o) => (await get()).run(o),
    readBinaryFile: async (o) => (await get()).readBinaryFile(o),
    writeBinaryFile: async (o) => (await get()).writeBinaryFile(o),
  };
}

/**
 * A host over local folders (MCP, AI SDK with `outDir`): made files go into
 * `outDir`, symlinks at the target are replaced, never followed; input files
 * are read only from inside the allowed folders, after resolving symlinks.
 * In-place edits may overwrite files inside `outDir` only.
 */
export function folderHost(options: FolderHostOptions): ToolHost {
  const { outDir, cwd } = options;
  const roots = [...(options.allowDirs ?? []), outDir];
  return {
    read: async (path, maxBytes) => {
      let real: string;
      try {
        real = await resolveAllowedFile(path, roots, cwd);
      } catch (error) {
        if (error instanceof PathNotAllowedError && error.message.startsWith("No file at")) return null;
        throw error;
      }
      return readFileCapped(real, maxBytes);
    },
    save: (filename, bytes) => writeIntoDir(outDir, filename, bytes),
    write: async (path, bytes) => {
      const { basename, dirname, resolve } = await import("node:path");
      const { realpath } = await import("node:fs/promises");
      const target = resolve(cwd ?? process.cwd(), path);
      const [dir, out] = await Promise.all([realpath(dirname(target)).catch(() => dirname(target)), realpath(outDir).catch(() => resolve(outDir))]);
      if (dir !== out) throw new PathNotAllowedError(`${path} is outside ${outDir}; an edit in place may only overwrite a file there.`);
      return writeIntoDir(outDir, basename(target), bytes);
    },
    ...(options.localRender ? { localRunner: lazyHostRunner() } : {}),
  };
}

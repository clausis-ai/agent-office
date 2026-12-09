// An in-memory stand-in for eve's sandbox handle and tool context, so the tools'
// `execute` and `toModelOutput` run without an agent.

export interface FakeSandbox {
  files: Map<string, Uint8Array>;
  writeBinaryFile(options: { path: string; content: Uint8Array }): Promise<void>;
  readFile(options: { path: string }): Promise<ReadableStream<Uint8Array> | null>;
  resolvePath(path: string): string;
}

export function fakeSandbox(chunkSize = 64 * 1024): FakeSandbox {
  const files = new Map<string, Uint8Array>();
  const resolvePath = (path: string) => (path.startsWith("/") ? path : `/workspace/${path}`);
  return {
    files,
    resolvePath,
    async writeBinaryFile({ path, content }) {
      files.set(resolvePath(path), content);
    },
    async readFile({ path }) {
      const bytes = files.get(resolvePath(path));
      if (!bytes) return null;
      let at = 0;
      return new ReadableStream<Uint8Array>({
        pull(controller) {
          if (at >= bytes.length) return controller.close();
          controller.enqueue(bytes.subarray(at, at + chunkSize));
          at += chunkSize;
        },
      });
    },
  };
}

/** A tool context with only `getSandbox`; the tools use nothing else. */
export function fakeContext(sandbox: FakeSandbox): never {
  return { getSandbox: async () => sandbox } as never;
}

/**
 * A sandbox backed by a temp folder on this machine, with `run` (sh), so the
 * preview's level 2 runs where LibreOffice is installed locally.
 */
export async function hostSandbox(): Promise<FakeSandbox & { root: string; run: (o: { command: string; signal?: AbortSignal }) => Promise<{ exitCode: number; stdout: string; stderr: string }>; readBinaryFile: (o: { path: string }) => Promise<Uint8Array | null>; dispose: () => Promise<void> }> {
  const { mkdtemp, mkdir, readFile, rm, writeFile } = await import("node:fs/promises");
  const { tmpdir } = await import("node:os");
  const { dirname, join } = await import("node:path");
  const { exec } = await import("node:child_process");
  const root = await mkdtemp(join(tmpdir(), "eve-office-sandbox-"));
  // Each sandbox has its own temp folder, so packages tested side by side do not see each other's renders.
  const tmp = join(root, ".tmp");
  await mkdir(tmp);
  const resolvePath = (path: string) => (path.startsWith("/") ? path : join(root, path));
  const files = new Map<string, Uint8Array>();
  const readBinaryFile = async ({ path }: { path: string }) => readFile(resolvePath(path)).then((b) => new Uint8Array(b), () => null);
  return {
    root,
    files,
    resolvePath,
    async writeBinaryFile({ path, content }) {
      await mkdir(dirname(resolvePath(path)), { recursive: true });
      await writeFile(resolvePath(path), content);
      files.set(resolvePath(path), content);
    },
    readBinaryFile,
    async readFile({ path }) {
      const bytes = await readBinaryFile({ path });
      return bytes ? new Blob([bytes]).stream() : null;
    },
    run: ({ command, signal }) =>
      new Promise((resolve) => {
        exec(command, { cwd: root, shell: "/bin/sh", signal, env: { ...process.env, TMPDIR: tmp }, maxBuffer: 64 << 20 }, (err, stdout, stderr) =>
          resolve({ exitCode: err ? (typeof err.code === "number" ? err.code : 1) : 0, stdout: String(stdout), stderr: String(stderr) }),
        );
      }),
    dispose: () => rm(root, { recursive: true, force: true }),
  };
}

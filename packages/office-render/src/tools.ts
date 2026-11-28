import { execFile, spawn } from "node:child_process";
import { existsSync } from "node:fs";
import { mkdtemp, mkdir, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { pathToFileURL } from "node:url";

/** Absolute paths of the external binaries the toolkit shells out to. */
export interface OfficeTools {
  soffice: string;
  pdftoppm: string;
}

/** Thrown when LibreOffice or Poppler is not installed where the code runs (e.g. a serverless function). */
export class OfficeToolsUnavailableError extends Error {
  constructor(missing: string) {
    super(`office-render: ${missing} not found`);
    this.name = "OfficeToolsUnavailableError";
  }
}

const SOFFICE_CANDIDATES = [
  "/opt/homebrew/bin/soffice",
  "/usr/local/bin/soffice",
  "/usr/bin/soffice",
  "/usr/bin/libreoffice",
  "/usr/lib/libreoffice/program/soffice",
  "/Applications/LibreOffice.app/Contents/MacOS/soffice",
];
const PDFTOPPM_CANDIDATES = ["/opt/homebrew/bin/pdftoppm", "/usr/local/bin/pdftoppm", "/usr/bin/pdftoppm"];

function firstExisting(envValue: string | undefined, candidates: string[]): string | null {
  if (envValue && existsSync(envValue)) return envValue;
  return candidates.find((p) => existsSync(p)) ?? null;
}

/** Locates soffice + pdftoppm; env overrides: OFFICE_SOFFICE_PATH, OFFICE_PDFTOPPM_PATH. */
export function findOfficeTools(): OfficeTools | null {
  const soffice = firstExisting(process.env.OFFICE_SOFFICE_PATH, SOFFICE_CANDIDATES);
  const pdftoppm = firstExisting(process.env.OFFICE_PDFTOPPM_PATH, PDFTOPPM_CANDIDATES);
  return soffice && pdftoppm ? { soffice, pdftoppm } : null;
}

export function requireOfficeTools(): OfficeTools {
  const tools = findOfficeTools();
  if (!tools) throw new OfficeToolsUnavailableError("soffice/pdftoppm");
  return tools;
}

/** BCP 47 tag LibreOffice accepts for its locale setting (number/date formats). */
export function normalizeLocale(locale: string | undefined): string {
  if (!locale) return "en-US";
  const [lang, region] = locale.replace("_", "-").split("-");
  const defaults: Record<string, string> = {
    hu: "HU",
    cs: "CZ",
    sk: "SK",
    pl: "PL",
    sl: "SI",
    hr: "HR",
    de: "DE",
    bg: "BG",
    ro: "RO",
    sr: "RS",
    en: "US",
  };
  const l = (lang ?? "en").toLowerCase();
  const r = (region ?? defaults[l] ?? "").toUpperCase();
  return r ? `${l}-${r}` : l;
}

/**
 * Per-call LibreOffice profile. Two settings matter for us:
 * - OOXMLRecalcMode/ODFRecalcMode = 0 ("always"): writers like rust_xlsxwriter store cached 0s,
 *   and LibreOffice trusts cached values by default, so without this every number is stale.
 * - ooSetupSystemLocale: number/date formats render per locale (`#,##0` is "31 937 500" in hu-HU).
 */
export function profileXcu(locale: string): string {
  const item = (path: string, name: string, value: string | number) =>
    `<item oor:path="${path}"><prop oor:name="${name}" oor:op="fuse"><value>${value}</value></prop></item>`;
  return [
    '<?xml version="1.0" encoding="UTF-8"?>',
    '<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">',
    item("/org.openoffice.Office.Calc/Formula/Load", "OOXMLRecalcMode", 0),
    item("/org.openoffice.Office.Calc/Formula/Load", "ODFRecalcMode", 0),
    item("/org.openoffice.Setup/L10N", "ooSetupSystemLocale", locale),
    "</oor:items>",
    "",
  ].join("\n");
}

/**
 * Runs a binary with a time limit. On timeout the promise rejects at once, the
 * child's process group is killed and, when `marker` is given, so is every
 * process whose command line holds it. `soffice` is often a shell wrapper, and
 * LibreOffice on macOS can leave its group; killing only the wrapper left it
 * running and holding the output pipes, so the call returned only when
 * LibreOffice gave up minutes later.
 */
export function run(cmd: string, args: string[], timeoutMs: number, marker?: string): Promise<{ stdout: string; stderr: string }> {
  return new Promise((resolve, reject) => {
    const group = process.platform !== "win32";
    let settled = false;
    const out: Buffer[] = [];
    const err: Buffer[] = [];
    let size = 0;
    const child = spawn(cmd, args, { detached: group, stdio: ["ignore", "pipe", "pipe"] });
    const collect = (into: Buffer[]) => (b: Buffer) => {
      size += b.length;
      if (size <= 16 * 1024 * 1024) into.push(b);
    };
    child.stdout.on("data", collect(out));
    child.stderr.on("data", collect(err));
    const finish = (error: Error | null) => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      const stdout = Buffer.concat(out).toString("utf8");
      const stderr = Buffer.concat(err).toString("utf8");
      if (error) reject(new Error(`${cmd} failed: ${error.message}${stderr ? `\n${stderr}` : ""}`));
      else resolve({ stdout, stderr });
    };
    child.on("error", (e) => finish(e));
    child.on("close", (code, signal) => finish(code === 0 ? null : new Error(`Command failed: ${cmd} ${args.join(" ")} (${signal ?? `exit code ${code}`})`)));
    const timer = setTimeout(() => {
      try {
        if (group && child.pid) process.kill(-child.pid, "SIGKILL");
      } catch {
        // The group is already gone.
      }
      child.kill("SIGKILL");
      if (marker && group) execFile("pkill", ["-9", "-f", marker], () => undefined);
      child.stdout.destroy();
      child.stderr.destroy();
      finish(new Error(`timed out after ${timeoutMs} ms`));
    }, timeoutMs);
  });
}

/** A scratch directory with `in/`, `out/` and a fresh LibreOffice profile; removed by `dispose`. */
export async function scratch(locale: string) {
  const root = await mkdtemp(join(tmpdir(), "office-render-"));
  const profile = join(root, "profile");
  await mkdir(join(profile, "user"), { recursive: true });
  await writeFile(join(profile, "user", "registrymodifications.xcu"), profileXcu(locale));
  await mkdir(join(root, "in"));
  await mkdir(join(root, "out"));
  return {
    root,
    inDir: join(root, "in"),
    outDir: join(root, "out"),
    profileUrl: pathToFileURL(profile).href,
    dispose: () => rm(root, { recursive: true, force: true }),
  };
}

export async function soffice(
  tools: OfficeTools,
  profileUrl: string,
  convertTo: string,
  input: string,
  outDir: string,
  timeoutMs: number,
): Promise<void> {
  await run(
    tools.soffice,
    [`-env:UserInstallation=${profileUrl}`, "--headless", "--norestore", "--nolockcheck", "--convert-to", convertTo, "--outdir", outDir, input],
    timeoutMs,
    // The scratch profile path is unique to this run, so it names exactly our LibreOffice processes.
    profileUrl,
  );
}

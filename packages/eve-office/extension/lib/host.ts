import { type CreateOptions, sandboxHost, type ToolHost } from "@vatsonai/office-tools";

import extension from "../extension";
import { ironcalcResolveFrom } from "./ironcalc";

// The tools run in @vatsonai/office-tools; this file connects them to eve:
// files are read from the session sandbox and made files go to `office/`
// there (see README, "How files reach the person"). No file part is sent to
// the model.

/** Folder, relative to the sandbox workspace root, that made files go to. */
export const OUTPUT_DIR = "office";

/** The part of eve's tool context the tools use. */
interface SandboxContext {
  getSandbox(): Promise<unknown>;
}

export async function hostFor(ctx: SandboxContext): Promise<ToolHost> {
  return sandboxHost((await ctx.getSandbox()) as Parameters<typeof sandboxHost>[0], { outputDir: OUTPUT_DIR });
}

/** The create tools' settings from the mount configuration. */
export function createOptions(): CreateOptions {
  const { locale, recalc, provenance } = extension.config;
  return { locale, recalc, provenance, evaluateResolveFrom: ironcalcResolveFrom() };
}

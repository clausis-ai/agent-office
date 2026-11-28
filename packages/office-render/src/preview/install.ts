import type { PreviewRunner } from "./types";

// Sandbox setup for level 2: LibreOffice (only the three apps the preview
// opens) and Poppler on an apt-based image such as eve's default image
// (Ubuntu, passwordless sudo). Run it in a sandbox environment's `prepare`
// callback, so it lands once in the snapshot or image every session starts from.

/**
 * Debian/Ubuntu packages level 2 needs. Carlito stands in for Calibri, the
 * default font of every file, with the same widths; Liberation fonts stand in
 * for Arial, Times New Roman and Courier New.
 */
export const OFFICE_PREVIEW_PACKAGES = ["libreoffice-impress", "libreoffice-calc", "libreoffice-writer", "poppler-utils", "fonts-crosextra-carlito", "fonts-liberation"] as const;

/** The shell command that installs them (no recommends, apt lists removed after). */
export const OFFICE_PREVIEW_INSTALL_COMMAND = `sudo apt-get update -qq && sudo DEBIAN_FRONTEND=noninteractive apt-get install -y -qq --no-install-recommends ${OFFICE_PREVIEW_PACKAGES.join(" ")} && sudo rm -rf /var/lib/apt/lists/*`;

/** Installs LibreOffice and Poppler in a sandbox (an eve `prepare` callback's handle); throws with the output when it fails. */
export async function installOfficePreview(sandbox: Pick<PreviewRunner, "run">): Promise<void> {
  const r = await sandbox.run({ command: OFFICE_PREVIEW_INSTALL_COMMAND });
  if (r.exitCode !== 0) throw new Error(`Installing LibreOffice and Poppler failed (exit ${r.exitCode}):\n${r.stderr.slice(-2000)}`);
}

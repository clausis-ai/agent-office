/** Largest file `read_text` reads, in bytes (50 MiB, the office-read zip cap). */
export const MAX_READ_BYTES = 50 * 1024 * 1024;

/** Largest file a create tool makes. */
export const MAX_OUTPUT_BYTES = 25 * 1024 * 1024;

export const MEDIA_TYPES = {
  xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  pptx: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
  docx: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  csv: "text/csv",
  pdf: "application/pdf",
} as const;

export type OutputKind = keyof typeof MEDIA_TYPES;

/**
 * A safe file name: no folders, no leading dots, only letters, digits, `-`,
 * `_` and `.` (spaces become `-`, so the path needs no quoting in a shell), at
 * most 100 characters, and the right extension.
 */
export function safeFilename(name: string | undefined, kind: OutputKind, fallback: string): string {
  const base = (name ?? "")
    .split(/[\\/]/)
    .pop()!
    .normalize("NFKD")
    .replace(/[^\p{L}\p{N} ._-]+/gu, "")
    .trim()
    .replace(/\s+/g, "-")
    .replace(/^[.-]+/, "")
    .replace(new RegExp(`\\.${kind}$`, "i"), "")
    .slice(0, 100)
    .replace(/[.-]+$/, "");
  return `${base || fallback}.${kind}`;
}

/** Throws when the bytes are over {@link MAX_OUTPUT_BYTES}. */
export function assertOutputSize(kind: OutputKind, bytes: Uint8Array): void {
  if (bytes.length > MAX_OUTPUT_BYTES) {
    throw new Error(`The ${kind} file is ${bytes.length} bytes; the limit is ${MAX_OUTPUT_BYTES}. Make the spec smaller.`);
  }
}

export function kib(bytes: number): string {
  return bytes < 1024 ? `${bytes} B` : `${(bytes / 1024).toFixed(1)} KB`;
}

export function plural(n: number, word: string): string {
  return `${n} ${word}${n === 1 ? "" : "s"}`;
}

/** Fills `key` from the default locale when the spec leaves it out. */
export function withLocale<T extends Record<string, unknown>>(spec: T, key: string, locale: string): T {
  return spec[key] === undefined || spec[key] === null || spec[key] === "" ? { ...spec, [key]: locale } : spec;
}

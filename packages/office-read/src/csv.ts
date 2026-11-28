import type { PartText } from "./types";

// CSV and other delimited text: decoded and returned as written, with line
// ends made uniform. A byte order mark picks UTF-8 or UTF-16; text that is not
// valid UTF-8 is read as Windows-1252, the usual encoding of older exports.

export function decodeText(bytes: Uint8Array): string {
  if (bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) return new TextDecoder("utf-8").decode(bytes.subarray(3));
  if (bytes[0] === 0xff && bytes[1] === 0xfe) return new TextDecoder("utf-16le").decode(bytes.subarray(2));
  if (bytes[0] === 0xfe && bytes[1] === 0xff) return new TextDecoder("utf-16be").decode(bytes.subarray(2));
  try {
    return new TextDecoder("utf-8", { fatal: true }).decode(bytes);
  } catch {
    return new TextDecoder("windows-1252").decode(bytes);
  }
}

/** True when the start of the file reads as text: a UTF-16 byte order mark, or no NUL and few control bytes. */
export function looksLikeText(bytes: Uint8Array): boolean {
  if ((bytes[0] === 0xff && bytes[1] === 0xfe) || (bytes[0] === 0xfe && bytes[1] === 0xff)) return true;
  const head = bytes.subarray(0, 8192);
  let control = 0;
  for (const b of head) {
    if (b === 0) return false;
    if (b < 0x09 || (b > 0x0d && b < 0x20)) control++;
  }
  return control <= head.length / 100;
}

export function csvText(bytes: Uint8Array): PartText {
  return { text: decodeText(bytes).replace(/\r\n?/g, "\n").replace(/\n+$/, ""), truncated: false, flags: {} };
}

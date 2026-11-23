import { inflateRawSync } from "node:zlib";

// Bounds for a zip before JSZip sees it. JSZip inflates every entry it is
// asked for with no cap, so a crafted file (a zip bomb, a header that lies
// about the size, tens of thousands of entries) could make preview or
// validatePackage allocate without bound. This reads the central directory,
// refuses encrypted and ZIP64 archives and anything past the limits, and
// inflates each deflated entry once with an output cap, so a size that lies
// in the header cannot get past it.

export interface ZipBounds {
  maxBytes: number;
  maxEntries: number;
  maxEntryBytes: number;
  maxTotalBytes: number;
}

export const ZIP_BOUNDS: ZipBounds = {
  maxBytes: 100 * 1024 * 1024,
  maxEntries: 10_000,
  maxEntryBytes: 100 * 1024 * 1024,
  maxTotalBytes: 500 * 1024 * 1024,
};

const EOCD = 0x06054b50;
const CENTRAL = 0x02014b50;
const LOCAL = 0x04034b50;

/** Why the zip is refused, or null when it is within bounds. Not a zip at all is left to the caller. */
export function zipProblem(bytes: Uint8Array, bounds: ZipBounds = ZIP_BOUNDS): string | null {
  if (bytes.length < 22) return "the file is too short to be a zip";
  if (bytes.length > bounds.maxBytes) return `the file is ${bytes.length} bytes; the limit is ${bounds.maxBytes}`;
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const u16 = (at: number) => view.getUint16(at, true);
  const u32 = (at: number) => view.getUint32(at, true);
  let eocd = -1;
  for (let at = bytes.length - 22; at >= Math.max(0, bytes.length - 22 - 0xffff); at--) {
    if (u32(at) === EOCD) {
      eocd = at;
      break;
    }
  }
  if (eocd < 0) return "not a readable zip file (no central directory; truncated?)";
  const count = u16(eocd + 10);
  const dirOffset = u32(eocd + 16);
  if (count === 0xffff || dirOffset === 0xffffffff) return "ZIP64 archives are not supported";
  if (count > bounds.maxEntries) return `the archive has ${count} entries; the limit is ${bounds.maxEntries}`;
  let total = 0;
  let at = dirOffset;
  for (let i = 0; i < count; i++) {
    if (at + 46 > bytes.length || u32(at) !== CENTRAL) return "broken zip central directory";
    const flags = u16(at + 8);
    const method = u16(at + 10);
    const compressed = u32(at + 20);
    const size = u32(at + 24);
    const nameLength = u16(at + 28);
    const local = u32(at + 42);
    const name = new TextDecoder().decode(bytes.subarray(at + 46, at + 46 + nameLength));
    at += 46 + nameLength + u16(at + 30) + u16(at + 32);
    if (flags & 1) return "the file is encrypted (password protected)";
    if (size > bounds.maxEntryBytes) return `entry ${name} unpacks to ${size} bytes; the limit is ${bounds.maxEntryBytes}`;
    total += size;
    if (total > bounds.maxTotalBytes) return `the archive unpacks to more than ${bounds.maxTotalBytes} bytes`;
    if (method !== 8) continue;
    if (local + 30 > bytes.length || u32(local) !== LOCAL) return `broken zip entry ${name}`;
    const start = local + 30 + u16(local + 26) + u16(local + 28);
    try {
      // One byte over the declared size is enough to see a header that lies.
      const out = inflateRawSync(bytes.subarray(start, start + compressed), { maxOutputLength: size + 1 });
      if (out.length > size) return `entry ${name} unpacks to more than its header declares`;
    } catch (e) {
      if ((e as { code?: string }).code === "ERR_BUFFER_TOO_LARGE") return `entry ${name} unpacks to more than its header declares`;
      return `entry ${name} is damaged and cannot be inflated`;
    }
  }
  return null;
}

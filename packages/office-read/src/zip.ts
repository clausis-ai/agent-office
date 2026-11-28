import * as zlib from "node:zlib";

// A small zip reader with hard limits, so a crafted file cannot make the
// reader allocate without bound. It reads the central directory, refuses
// encrypted entries, ZIP64 archives and more entries or uncompressed bytes than
// the limits allow, and inflates each entry with an output cap, so a size that
// lies in the header cannot get past it either. Each entry's CRC-32 is checked,
// so damaged bytes are an error rather than garbled text.

export interface ZipLimits {
  /** Largest input file in bytes. Default 50 MiB. */
  maxBytes: number;
  /** Most entries in the archive. Default 5000. */
  maxEntries: number;
  /** Largest uncompressed size of one entry. Default 100 MiB. */
  maxEntryBytes: number;
  /** Largest uncompressed size of all entries together. Default 300 MiB. */
  maxTotalBytes: number;
}

export const DEFAULT_ZIP_LIMITS: ZipLimits = {
  maxBytes: 50 * 1024 * 1024,
  maxEntries: 5000,
  maxEntryBytes: 100 * 1024 * 1024,
  maxTotalBytes: 300 * 1024 * 1024,
};

export type ReadErrorCode = "unsupported" | "too_large" | "corrupt";

export class OfficeReadError extends Error {
  readonly code: ReadErrorCode;
  constructor(code: ReadErrorCode, message: string) {
    super(message);
    this.name = "OfficeReadError";
    this.code = code;
  }
}

const CRC_TABLE = Array.from({ length: 256 }, (_, n) => {
  let c = n;
  for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
  return c >>> 0;
});

/** CRC-32 of the bytes: zlib's when Node has it (20.15 and later), else a table. */
function crc32(data: Uint8Array): number {
  const native = (zlib as { crc32?: (d: Uint8Array) => number }).crc32;
  if (native) return native(data) >>> 0;
  let c = 0xffffffff;
  for (let i = 0; i < data.length; i++) c = CRC_TABLE[(c ^ data[i]!) & 0xff]! ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}

interface Entry {
  crc: number;
  method: number;
  compressedSize: number;
  size: number;
  localOffset: number;
}

export interface ZipArchive {
  names: string[];
  has(name: string): boolean;
  /** The entry as UTF-8 text, or null when it is missing. */
  text(name: string): string | null;
}

const EOCD = 0x06054b50;
const CENTRAL = 0x02014b50;
const LOCAL = 0x04034b50;

export function isZip(bytes: Uint8Array): boolean {
  return bytes.length >= 4 && bytes[0] === 0x50 && bytes[1] === 0x4b && bytes[2] === 0x03 && bytes[3] === 0x04;
}

export function openZip(bytes: Uint8Array, limits: ZipLimits = DEFAULT_ZIP_LIMITS): ZipArchive {
  if (bytes.length > limits.maxBytes) throw new OfficeReadError("too_large", `File is ${bytes.length} bytes; the limit is ${limits.maxBytes}`);
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const u16 = (at: number) => view.getUint16(at, true);
  const u32 = (at: number) => view.getUint32(at, true);

  // The end-of-central-directory record sits in the last 64 KiB + 22 bytes.
  let eocd = -1;
  for (let at = bytes.length - 22; at >= Math.max(0, bytes.length - 22 - 0xffff); at--) {
    if (u32(at) === EOCD) {
      eocd = at;
      break;
    }
  }
  if (eocd < 0) throw new OfficeReadError("corrupt", "Not a readable zip file (no central directory)");
  const count = u16(eocd + 10);
  const dirOffset = u32(eocd + 16);
  if (count === 0xffff || dirOffset === 0xffffffff) throw new OfficeReadError("unsupported", "ZIP64 archives are not supported");
  if (count > limits.maxEntries) throw new OfficeReadError("too_large", `Archive has ${count} entries; the limit is ${limits.maxEntries}`);

  const decoder = new TextDecoder("utf-8");
  const entries = new Map<string, Entry>();
  let total = 0;
  let at = dirOffset;
  for (let i = 0; i < count; i++) {
    if (at + 46 > bytes.length || u32(at) !== CENTRAL) throw new OfficeReadError("corrupt", "Broken zip central directory");
    const flags = u16(at + 8);
    const method = u16(at + 10);
    const crc = u32(at + 16);
    const compressedSize = u32(at + 20);
    const size = u32(at + 24);
    const nameLength = u16(at + 28);
    const extraLength = u16(at + 30);
    const commentLength = u16(at + 32);
    const localOffset = u32(at + 42);
    const name = decoder.decode(bytes.subarray(at + 46, at + 46 + nameLength));
    at += 46 + nameLength + extraLength + commentLength;
    if (flags & 1) throw new OfficeReadError("unsupported", "The file is encrypted");
    if (size === 0xffffffff || compressedSize === 0xffffffff) throw new OfficeReadError("unsupported", "ZIP64 entries are not supported");
    if (size > limits.maxEntryBytes) throw new OfficeReadError("too_large", `Entry ${name} unpacks to ${size} bytes; the limit is ${limits.maxEntryBytes}`);
    total += size;
    if (total > limits.maxTotalBytes) throw new OfficeReadError("too_large", `Archive unpacks to more than ${limits.maxTotalBytes} bytes`);
    if (!name.endsWith("/")) entries.set(name, { crc, method, compressedSize, size, localOffset });
  }

  const read = (name: string): Uint8Array | null => {
    const e = entries.get(name);
    if (!e) return null;
    if (e.localOffset + 30 > bytes.length || u32(e.localOffset) !== LOCAL) throw new OfficeReadError("corrupt", `Broken zip entry ${name}`);
    const start = e.localOffset + 30 + u16(e.localOffset + 26) + u16(e.localOffset + 28);
    const data = bytes.subarray(start, start + e.compressedSize);
    const checked = (out: Uint8Array) => {
      if (crc32(out) !== e.crc) throw new OfficeReadError("corrupt", `Entry ${name} is damaged (checksum mismatch)`);
      return out;
    };
    if (e.method === 0) return checked(data);
    if (e.method !== 8) throw new OfficeReadError("unsupported", `Entry ${name} uses compression method ${e.method}`);
    let out: Uint8Array;
    try {
      // One byte over the declared size is enough to see a header that lies.
      out = zlib.inflateRawSync(data, { maxOutputLength: Math.min(e.size, limits.maxEntryBytes) + 1 });
    } catch (error) {
      if ((error as { code?: string }).code === "ERR_BUFFER_TOO_LARGE") throw new OfficeReadError("too_large", `Entry ${name} unpacks to more than it declares`);
      throw new OfficeReadError("corrupt", `Entry ${name} cannot be inflated`);
    }
    if (out.length > e.size) throw new OfficeReadError("too_large", `Entry ${name} unpacks to more than it declares`);
    return checked(out);
  };

  return {
    names: [...entries.keys()],
    has: (name) => entries.has(name),
    text: (name) => {
      const data = read(name);
      return data ? decoder.decode(data) : null;
    },
  };
}

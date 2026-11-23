import { deflateRawSync, inflateRawSync } from "node:zlib";

// A zip reader and writer that keeps untouched entries exactly as they were:
// the local header, the compressed bytes and the data descriptor of an entry
// nobody changed are copied byte for byte. Only entries that were changed or
// added are deflated again. The reader has hard limits, so a crafted file
// cannot make it allocate without bound.

export interface ZipLimits {
  /** Largest input file in bytes. Default 50 MiB. */
  maxBytes: number;
  /** Most entries in the archive. Default 5000. */
  maxEntries: number;
  /** Largest uncompressed size of one entry. Default 100 MiB. */
  maxEntryBytes: number;
}

export const DEFAULT_ZIP_LIMITS: ZipLimits = {
  maxBytes: 50 * 1024 * 1024,
  maxEntries: 5000,
  maxEntryBytes: 100 * 1024 * 1024,
};

export class ZipError extends Error {
  constructor(message: string) {
    super(message);
    this.name = "ZipError";
  }
}

/** One entry as it sits in the archive. */
export interface RawEntry {
  name: string;
  method: number;
  flags: number;
  crc: number;
  compressedSize: number;
  size: number;
  /** The whole local record: header, name, extra, data and data descriptor. */
  local: Uint8Array;
  /** The central directory record, without the offset fix-up. */
  central: Uint8Array;
}

const EOCD = 0x06054b50;
const CENTRAL = 0x02014b50;
const LOCAL = 0x04034b50;
const DESCRIPTOR = 0x08074b50;

export function isZip(bytes: Uint8Array): boolean {
  return bytes.length >= 4 && bytes[0] === 0x50 && bytes[1] === 0x4b && bytes[2] === 0x03 && bytes[3] === 0x04;
}

/** Reads the central directory and every entry's raw local record. */
export function readEntries(bytes: Uint8Array, limits: ZipLimits = DEFAULT_ZIP_LIMITS): RawEntry[] {
  if (bytes.length > limits.maxBytes) throw new ZipError(`File is ${bytes.length} bytes; the limit is ${limits.maxBytes}`);
  if (!isZip(bytes)) throw new ZipError("Not an Office file (not a zip package)");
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
  if (eocd < 0) throw new ZipError("Not a readable zip file (no central directory)");
  const count = u16(eocd + 10);
  const dirOffset = u32(eocd + 16);
  if (count === 0xffff || dirOffset === 0xffffffff) throw new ZipError("ZIP64 archives are not supported");
  if (count > limits.maxEntries) throw new ZipError(`Archive has ${count} entries; the limit is ${limits.maxEntries}`);
  const decoder = new TextDecoder("utf-8");
  const entries: RawEntry[] = [];
  let at = dirOffset;
  for (let i = 0; i < count; i++) {
    if (at + 46 > bytes.length || u32(at) !== CENTRAL) throw new ZipError("Corrupt zip central directory");
    const flags = u16(at + 8);
    const method = u16(at + 10);
    const crc = u32(at + 16);
    const compressedSize = u32(at + 20);
    const size = u32(at + 24);
    const nameLen = u16(at + 28);
    const extraLen = u16(at + 30);
    const commentLen = u16(at + 32);
    const localOffset = u32(at + 42);
    const name = decoder.decode(bytes.subarray(at + 46, at + 46 + nameLen));
    const central = bytes.slice(at, at + 46 + nameLen + extraLen + commentLen);
    at += 46 + nameLen + extraLen + commentLen;
    if (flags & 1) throw new ZipError("Encrypted files are not supported");
    if (size > limits.maxEntryBytes) throw new ZipError(`Entry ${name} is ${size} bytes; the limit is ${limits.maxEntryBytes}`);
    if (localOffset + 30 > bytes.length || u32(localOffset) !== LOCAL) throw new ZipError(`Corrupt local header for ${name}`);
    const dataStart = localOffset + 30 + u16(localOffset + 26) + u16(localOffset + 28);
    let end = dataStart + compressedSize;
    if (flags & 8) end += end + 4 <= bytes.length && u32(end) === DESCRIPTOR ? 16 : 12;
    if (end > bytes.length) throw new ZipError(`Entry ${name} runs past the end of the file`);
    entries.push({ name, method, flags, crc, compressedSize, size, local: bytes.subarray(localOffset, end), central });
  }
  return entries;
}

/** The uncompressed bytes of a raw entry. */
export function entryData(entry: RawEntry, limits: ZipLimits = DEFAULT_ZIP_LIMITS): Uint8Array {
  const view = new DataView(entry.local.buffer, entry.local.byteOffset, entry.local.byteLength);
  const start = 30 + view.getUint16(26, true) + view.getUint16(28, true);
  const data = entry.local.subarray(start, start + entry.compressedSize);
  if (entry.method === 0) return data;
  if (entry.method !== 8) throw new ZipError(`Entry ${entry.name} uses compression method ${entry.method}`);
  try {
    return new Uint8Array(inflateRawSync(data, { maxOutputLength: Math.max(1, limits.maxEntryBytes) }));
  } catch {
    throw new ZipError(`Entry ${entry.name} could not be inflated`);
  }
}

const CRC_TABLE = (() => {
  const t = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    t[n] = c >>> 0;
  }
  return t;
})();

export function crc32(data: Uint8Array): number {
  let c = 0xffffffff;
  for (let i = 0; i < data.length; i++) c = CRC_TABLE[(c ^ data[i]!) & 0xff]! ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}

/** A new entry: deflated (stored when it is tiny), no data descriptor, a fixed 1980 date so builds repeat. */
export function newEntry(name: string, data: Uint8Array): RawEntry {
  const nameBytes = new TextEncoder().encode(name);
  const deflated = new Uint8Array(deflateRawSync(data, { level: 6 }));
  const stored = deflated.length >= data.length;
  const body = stored ? data : deflated;
  const method = stored ? 0 : 8;
  const crc = crc32(data);
  const flags = 0x0800; // UTF-8 names
  const local = new Uint8Array(30 + nameBytes.length + body.length);
  const lv = new DataView(local.buffer);
  lv.setUint32(0, LOCAL, true);
  lv.setUint16(4, 20, true);
  lv.setUint16(6, flags, true);
  lv.setUint16(8, method, true);
  lv.setUint16(10, 0, true); // time
  lv.setUint16(12, 0x21, true); // 1980-01-01
  lv.setUint32(14, crc, true);
  lv.setUint32(18, body.length, true);
  lv.setUint32(22, data.length, true);
  lv.setUint16(26, nameBytes.length, true);
  lv.setUint16(28, 0, true);
  local.set(nameBytes, 30);
  local.set(body, 30 + nameBytes.length);
  const central = new Uint8Array(46 + nameBytes.length);
  const cv = new DataView(central.buffer);
  cv.setUint32(0, CENTRAL, true);
  cv.setUint16(4, 20, true);
  cv.setUint16(6, 20, true);
  cv.setUint16(8, flags, true);
  cv.setUint16(10, method, true);
  cv.setUint16(12, 0, true);
  cv.setUint16(14, 0x21, true);
  cv.setUint32(16, crc, true);
  cv.setUint32(20, body.length, true);
  cv.setUint32(24, data.length, true);
  cv.setUint16(28, nameBytes.length, true);
  central.set(nameBytes, 46);
  return { name, method, flags, crc, compressedSize: body.length, size: data.length, local, central };
}

/** Writes entries in order; each central record gets its new local offset. */
export function writeEntries(entries: readonly RawEntry[]): Uint8Array {
  const localSize = entries.reduce((n, e) => n + e.local.length, 0);
  const centralSize = entries.reduce((n, e) => n + e.central.length, 0);
  if (entries.length > 0xfffe || localSize + centralSize > 0xfffffff0) throw new ZipError("Result is too large for a zip without ZIP64");
  const out = new Uint8Array(localSize + centralSize + 22);
  const view = new DataView(out.buffer);
  let at = 0;
  const offsets: number[] = [];
  for (const e of entries) {
    offsets.push(at);
    out.set(e.local, at);
    at += e.local.length;
  }
  const dirStart = at;
  entries.forEach((e, i) => {
    out.set(e.central, at);
    view.setUint32(at + 42, offsets[i]!, true);
    at += e.central.length;
  });
  view.setUint32(at, EOCD, true);
  view.setUint16(at + 8, entries.length, true);
  view.setUint16(at + 10, entries.length, true);
  view.setUint32(at + 12, at - dirStart, true);
  view.setUint32(at + 16, dirStart, true);
  return out;
}

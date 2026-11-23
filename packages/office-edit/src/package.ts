import { DEFAULT_ZIP_LIMITS, entryData, newEntry, readEntries, type RawEntry, writeEntries, type ZipLimits } from "./zip";
import { attr, escapeAttr, parseXml, type XmlNode } from "./xml";


// An Office package opened for editing. Parts are read on demand; a part is
// only written again when its text changed, so `save()` copies every other
// entry byte for byte (same order, same compressed bytes).

export interface Relationship {
  id: string;
  type: string;
  target: string;
  external: boolean;
}

export interface PartChanges {
  changed: string[];
  added: string[];
  removed: string[];
  unchanged: number;
}

const decoder = new TextDecoder("utf-8");
const encoder = new TextEncoder();

export class OfficePackage {
  private readonly entries: RawEntry[];
  private readonly original = new Map<string, RawEntry>();
  private readonly texts = new Map<string, string>();
  private readonly written = new Map<string, Uint8Array | string>();
  private readonly removed = new Set<string>();
  private readonly limits: ZipLimits;

  constructor(bytes: Uint8Array, limits: ZipLimits = DEFAULT_ZIP_LIMITS) {
    this.limits = limits;
    this.entries = readEntries(bytes, limits);
    for (const e of this.entries) this.original.set(e.name, e);
  }

  /** Part names (no leading slash), in archive order, added parts last. */
  get names(): string[] {
    const names = this.entries.map((e) => e.name).filter((n) => !this.removed.has(n));
    for (const n of this.written.keys()) if (!this.original.has(n) && !this.removed.has(n)) names.push(n);
    return names;
  }

  has(name: string): boolean {
    return !this.removed.has(name) && (this.written.has(name) || this.original.has(name));
  }

  bytes(name: string): Uint8Array | null {
    if (this.removed.has(name)) return null;
    const w = this.written.get(name);
    if (w !== undefined) return typeof w === "string" ? encoder.encode(w) : w;
    const e = this.original.get(name);
    return e ? entryData(e, this.limits) : null;
  }

  text(name: string): string | null {
    if (this.removed.has(name)) return null;
    const w = this.written.get(name);
    if (typeof w === "string") return w;
    if (w) return decoder.decode(w);
    let t = this.texts.get(name);
    if (t === undefined) {
      const e = this.original.get(name);
      if (!e) return null;
      t = decoder.decode(entryData(e, this.limits));
      this.texts.set(name, t);
    }
    return t;
  }

  /** Must exist; throws a plain message otherwise. */
  need(name: string): string {
    const t = this.text(name);
    if (t === null) throw new Error(`The file has no part ${name}`);
    return t;
  }

  write(name: string, content: string | Uint8Array): void {
    this.removed.delete(name);
    this.written.set(name, content);
  }

  remove(name: string): void {
    this.written.delete(name);
    if (this.original.has(name)) this.removed.add(name);
  }

  /** A free part name such as `ppt/slides/slide7.xml` for the pattern `ppt/slides/slide#.xml`. */
  freeName(pattern: string): string {
    for (let i = 1; ; i++) {
      const name = pattern.replace("#", String(i));
      if (!this.has(name)) return name;
    }
  }

  /** Writes the package: untouched entries as they were, changed ones deflated again. */
  save(): { bytes: Uint8Array; changes: PartChanges } {
    const out: RawEntry[] = [];
    const changes: PartChanges = { changed: [], added: [], removed: [...this.removed], unchanged: 0 };
    for (const e of this.entries) {
      if (this.removed.has(e.name)) continue;
      const w = this.written.get(e.name);
      if (w === undefined) {
        out.push(e);
        changes.unchanged++;
        continue;
      }
      const data = typeof w === "string" ? encoder.encode(w) : w;
      // Written back unchanged: keep the original record.
      if (sameBytes(data, entryData(e, this.limits))) {
        out.push(e);
        changes.unchanged++;
        continue;
      }
      out.push(newEntry(e.name, data));
      changes.changed.push(e.name);
    }
    for (const [name, w] of this.written) {
      if (this.original.has(name)) continue;
      out.push(newEntry(name, typeof w === "string" ? encoder.encode(w) : w));
      changes.added.push(name);
    }
    return { bytes: writeEntries(out), changes };
  }

  // Relationships ----------------------------------------------------------

  /** `ppt/slides/slide1.xml` -> `ppt/slides/_rels/slide1.xml.rels`; `` -> `_rels/.rels`. */
  static relsName(part: string): string {
    const slash = part.lastIndexOf("/");
    return `${part.slice(0, slash + 1)}_rels/${part.slice(slash + 1)}.rels`;
  }

  rels(part: string): Relationship[] {
    const text = this.text(OfficePackage.relsName(part));
    if (!text) return [];
    const root = parseXml(text);
    return root.children
      .flatMap((r) => r.children)
      .filter((n) => n.local === "Relationship")
      .map((n) => ({
        id: attr(text, n, "Id") ?? "",
        type: attr(text, n, "Type") ?? "",
        target: attr(text, n, "Target") ?? "",
        external: attr(text, n, "TargetMode") === "External",
      }));
  }

  /** The part a relationship points to, as a package name. */
  static resolve(from: string, target: string): string {
    if (target.startsWith("/")) return target.slice(1);
    const parts = from.split("/").slice(0, -1);
    for (const seg of target.split("/")) {
      if (seg === "..") parts.pop();
      else if (seg !== "." && seg !== "") parts.push(seg);
    }
    return parts.join("/");
  }

  /** A relative target from one part to another. */
  static relative(from: string, to: string): string {
    const a = from.split("/").slice(0, -1);
    const b = to.split("/");
    let i = 0;
    while (i < a.length && i < b.length - 1 && a[i] === b[i]) i++;
    return [...Array(a.length - i).fill(".."), ...b.slice(i)].join("/");
  }

  /** Targets (resolved) of the part's relationships whose type ends with `/<kind>`. */
  related(part: string, kind: string): { id: string; name: string }[] {
    return this.rels(part)
      .filter((r) => !r.external && r.type.endsWith(`/${kind}`))
      .map((r) => ({ id: r.id, name: OfficePackage.resolve(part, r.target) }));
  }

  /** Adds a relationship and returns its id. */
  addRel(part: string, type: string, target: string): string {
    const name = OfficePackage.relsName(part);
    let text =
      this.text(name) ??
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
    const ids = new Set([...text.matchAll(/\bId="([^"]*)"/g)].map((m) => m[1]));
    let n = ids.size + 1;
    while (ids.has(`rId${n}`)) n++;
    const id = `rId${n}`;
    const rel = `<Relationship Id="${id}" Type="${escapeAttr(type)}" Target="${escapeAttr(target)}"/>`;
    text = text.includes("</Relationships>") ? text.replace("</Relationships>", `${rel}</Relationships>`) : text.replace(/<Relationships([^>]*)\/>/, `<Relationships$1>${rel}</Relationships>`);
    this.write(name, text);
    return id;
  }

  removeRel(part: string, id: string): void {
    const name = OfficePackage.relsName(part);
    const text = this.text(name);
    if (!text) return;
    this.write(name, text.replace(new RegExp(`<Relationship\\b[^>]*\\bId="${id}"[^>]*/>`), ""));
  }

  // Content types ----------------------------------------------------------

  addOverride(part: string, contentType: string): void {
    const text = this.need("[Content_Types].xml");
    if (text.includes(`PartName="/${part}"`)) return;
    this.write("[Content_Types].xml", text.replace("</Types>", `<Override PartName="/${escapeAttr(part)}" ContentType="${contentType}"/></Types>`));
  }

  ensureDefault(extension: string, contentType: string): void {
    const text = this.need("[Content_Types].xml");
    if (new RegExp(`Extension="${extension}"`, "i").test(text)) return;
    this.write("[Content_Types].xml", text.replace(/(<Types\b[^>]*>)/, `$1<Default Extension="${extension}" ContentType="${contentType}"/>`));
  }

  removeOverride(part: string): void {
    const text = this.need("[Content_Types].xml");
    const next = text.replace(new RegExp(`<Override\\b[^>]*PartName="/${part.replace(/[.[\]]/g, "\\$&")}"[^>]*/>`), "");
    if (next !== text) this.write("[Content_Types].xml", next);
  }

  contentType(part: string): string | undefined {
    const text = this.need("[Content_Types].xml");
    const m = new RegExp(`<Override\\b[^>]*PartName="/${part.replace(/[.[\]]/g, "\\$&")}"[^>]*/>`).exec(text);
    return m ? /ContentType="([^"]*)"/.exec(m[0])?.[1] : undefined;
  }

  /** The main part, from the package relationships. */
  mainPart(): string {
    const rel = this.rels("").find((r) => r.type.endsWith("/officeDocument"));
    if (!rel) throw new Error("The file has no main document part");
    return OfficePackage.resolve("", rel.target);
  }
}

export function sameBytes(a: Uint8Array, b: Uint8Array): boolean {
  if (a.length !== b.length) return false;
  for (let i = 0; i < a.length; i++) if (a[i] !== b[i]) return false;
  return true;
}

export type { XmlNode };

const CONTENT_DEFAULTS: Record<string, string> = {
  vml: "application/vnd.openxmlformats-officedocument.vmlDrawing",
  png: "image/png",
  jpeg: "image/jpeg",
  jpg: "image/jpeg",
  xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
};

/** Copies a part and everything it links to into `dst`; returns its new name. */
export function copyTree(src: OfficePackage, dst: OfficePackage, part: string, done: Map<string, string>, fix: (name: string, xml: string) => string): string {
  const seen = done.get(part);
  if (seen) return seen;
  const pattern = part.replace(/(\d*)(\.[^./]+)$/, "#$2");
  const name = dst.freeName(pattern.includes("#") ? pattern : `${part}#`);
  done.set(part, name);
  const bytes = src.bytes(part)!;
  const isXml = /\.(xml|vml|rels)$/.test(part);
  dst.write(name, isXml ? fix(name, new TextDecoder().decode(bytes)) : bytes);
  const ct = src.contentType(part);
  if (ct) dst.addOverride(name, ct);
  else {
    const ext = part.split(".").pop()!.toLowerCase();
    if (CONTENT_DEFAULTS[ext]) dst.ensureDefault(ext, CONTENT_DEFAULTS[ext]!);
  }
  const rels = src.rels(part);
  if (rels.length) {
    const lines = rels.map((r) => {
      const target = r.external ? r.target : OfficePackage.relative(name, copyTree(src, dst, OfficePackage.resolve(part, r.target), done, fix));
      return `<Relationship Id="${escapeAttr(r.id)}" Type="${escapeAttr(r.type)}" Target="${escapeAttr(target)}"${r.external ? ' TargetMode="External"' : ""}/>`;
    });
    dst.write(OfficePackage.relsName(name), `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${lines.join("")}</Relationships>`);
  }
  return name;
}


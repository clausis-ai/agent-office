import { DEFAULT_ZIP_LIMITS, openZip } from "@vatsonai/office-read";
import JSZip from "jszip";

// A small Open Packaging Conventions toolkit for template inheritance: parts,
// content types and relationships of one package, copying a part with
// everything it links to from another package (new names where they clash),
// and dropping parts nothing links to any more. Template bytes are untrusted:
// they pass the office-read zip limits (size, entries, bombs) before JSZip
// loads them.

export interface Rel {
  id: string;
  type: string;
  /** Resolved part name, or the raw target for external links. */
  target: string;
  external: boolean;
}

const REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships";

export function relsPathOf(part: string): string {
  const i = part.lastIndexOf("/");
  return `${part.slice(0, i + 1)}_rels/${part.slice(i + 1)}.rels`;
}

function resolve(fromPart: string, target: string): string {
  const parts = target.startsWith("/") ? [] : fromPart.split("/").slice(0, -1);
  for (const seg of target.replace(/^\//, "").split("/")) {
    if (seg === "..") parts.pop();
    else if (seg && seg !== ".") parts.push(seg);
  }
  return parts.join("/");
}

/** Target of `to` written relative to the folder of `from`. */
export function relativeTarget(from: string, to: string): string {
  const a = from.split("/").slice(0, -1);
  const b = to.split("/");
  let i = 0;
  while (i < a.length && i < b.length - 1 && a[i] === b[i]) i++;
  return [...Array(a.length - i).fill(".."), ...b.slice(i)].join("/");
}

const escapeAttr = (s: string) => s.replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;");

export class Package {
  private constructor(readonly zip: JSZip) {}

  static async load(bytes: Uint8Array, checkLimits = true): Promise<Package> {
    if (checkLimits) openZip(bytes, DEFAULT_ZIP_LIMITS);
    return new Package(await JSZip.loadAsync(bytes));
  }

  get parts(): string[] {
    return Object.keys(this.zip.files).filter((n) => !this.zip.files[n]!.dir);
  }

  has(part: string): boolean {
    return !!this.zip.file(part);
  }

  async text(part: string): Promise<string | null> {
    const f = this.zip.file(part);
    return f ? f.async("string") : null;
  }

  async bytes(part: string): Promise<Uint8Array | null> {
    const f = this.zip.file(part);
    return f ? f.async("uint8array") : null;
  }

  set(part: string, data: string | Uint8Array): void {
    this.zip.file(part, data);
  }

  remove(part: string): void {
    this.zip.remove(part);
  }

  async rels(part: string): Promise<Rel[]> {
    const xml = await this.text(part === "" ? "_rels/.rels" : relsPathOf(part));
    if (!xml) return [];
    const out: Rel[] = [];
    for (const m of xml.matchAll(/<Relationship\b[^>]*>/g)) {
      const get = (n: string) => new RegExp(`\\s${n}="([^"]*)"`).exec(m[0])?.[1] ?? "";
      const external = get("TargetMode") === "External";
      const target = get("Target").replace(/&amp;/g, "&");
      out.push({ id: get("Id"), type: get("Type"), target: external ? target : resolve(part === "" ? "x" : part, target), external });
    }
    return out;
  }

  setRels(part: string, rels: readonly Rel[]): void {
    const path = part === "" ? "_rels/.rels" : relsPathOf(part);
    if (rels.length === 0) {
      this.remove(path);
      return;
    }
    const body = rels
      .map((r) => {
        const target = r.external ? r.target : part === "" ? r.target : relativeTarget(part, r.target);
        return `<Relationship Id="${escapeAttr(r.id)}" Type="${escapeAttr(r.type)}" Target="${escapeAttr(target)}"${r.external ? ' TargetMode="External"' : ""}/>`;
      })
      .join("");
    this.set(path, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${REL_NS}">${body}</Relationships>`);
  }

  /** A relationship id not used in the part's rels. */
  async freeRelId(part: string, prefix = "rIdT"): Promise<string> {
    const used = new Set((await this.rels(part)).map((r) => r.id));
    let n = 1;
    while (used.has(`${prefix}${n}`)) n++;
    return `${prefix}${n}`;
  }

  // Content types --------------------------------------------------------

  private async types(): Promise<string> {
    return (await this.text("[Content_Types].xml")) ?? '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"></Types>';
  }

  async contentType(part: string): Promise<string | null> {
    const xml = await this.types();
    const o = new RegExp(`<Override\\b[^>]*PartName="/${part.replace(/[.[\]]/g, "\\$&")}"[^>]*>`, "i").exec(xml);
    if (o) return /ContentType="([^"]*)"/.exec(o[0])?.[1] ?? null;
    const ext = part.split(".").pop()!.toLowerCase();
    const d = new RegExp(`<Default\\b[^>]*Extension="${ext}"[^>]*>`, "i").exec(xml);
    return d ? (/ContentType="([^"]*)"/.exec(d[0])?.[1] ?? null) : null;
  }

  async setOverride(part: string, type: string): Promise<void> {
    let xml = (await this.types()).replace(new RegExp(`<Override\\b[^>]*PartName="/${part.replace(/[.[\]]/g, "\\$&")}"[^>]*/>`, "i"), "");
    xml = xml.replace("</Types>", () => `<Override PartName="/${part}" ContentType="${type}"/></Types>`);
    this.set("[Content_Types].xml", xml);
  }

  async ensureDefault(ext: string, type: string): Promise<void> {
    const xml = await this.types();
    if (new RegExp(`<Default\\b[^>]*Extension="${ext}"`, "i").test(xml)) return;
    this.set("[Content_Types].xml", xml.replace(/(<Types\b[^>]*>)/, (_m: string, g1: string) => `${g1}<Default Extension="${ext}" ContentType="${type}"/>`));
  }

  /** Removes Override entries for parts that are gone. */
  async pruneTypes(): Promise<void> {
    const present = new Set(this.parts);
    const xml = await this.types();
    const next = xml.replace(/<Override\b[^>]*PartName="\/([^"]+)"[^>]*\/>/g, (tag, part: string) => (present.has(part) ? tag : ""));
    if (next !== xml) this.set("[Content_Types].xml", next);
  }

  /** Drops every part (and its rels) that no relationship chain from the package root reaches. */
  async collectGarbage(keep: readonly string[] = []): Promise<string[]> {
    const reached = new Set<string>(keep);
    const queue = [""];
    while (queue.length) {
      const part = queue.shift()!;
      for (const r of await this.rels(part)) {
        if (r.external || reached.has(r.target)) continue;
        reached.add(r.target);
        queue.push(r.target);
      }
    }
    const removed: string[] = [];
    for (const p of this.parts) {
      if (p === "[Content_Types].xml" || p.endsWith(".rels") || reached.has(p)) continue;
      this.remove(p);
      removed.push(p);
    }
    for (const p of this.parts.filter((n) => n.endsWith(".rels") && n !== "_rels/.rels")) {
      const owner = p.replace(/_rels\/([^/]+)\.rels$/, "$1");
      if (!this.has(owner)) this.remove(p);
    }
    await this.pruneTypes();
    return removed;
  }

  /** A part name like `wanted` that is free here and not in `taken`. */
  freeName(wanted: string, taken: ReadonlySet<string> = new Set()): string {
    if (!this.has(wanted) && !taken.has(wanted)) return wanted;
    const m = /^(.*?)(\d*)(\.[^./]+)$/.exec(wanted)!;
    let n = m[2] ? Number(m[2]) + 1 : 1;
    while (this.has(`${m[1]}${n}${m[3]}`) || taken.has(`${m[1]}${n}${m[3]}`)) n++;
    return `${m[1]}${n}${m[3]}`;
  }

  async write(): Promise<Uint8Array> {
    return this.zip.generateAsync({ type: "uint8array", compression: "DEFLATE", compressionOptions: { level: 6 } });
  }
}

/**
 * What to do with a link of a part being copied: return a part name in the
 * destination to point at it there (no copy), `null` to drop the link, or
 * `undefined` to copy the target too.
 */
export type Redirect = (rel: Rel, fromPart: string) => string | null | undefined;

/**
 * Copies `part` from `src` into `dst` with every part it links to, renaming
 * where a name is taken. Returns the new name. `names` maps source names to
 * destination names across calls, so shared targets are copied once.
 */
export async function copyPart(src: Package, dst: Package, part: string, redirect: Redirect, names = new Map<string, string>(), rename?: (part: string) => string): Promise<string> {
  const done = names.get(part);
  if (done) return done;
  const target = dst.freeName(rename ? rename(part) : part, new Set(names.values()));
  names.set(part, target);
  const data = await src.bytes(part);
  if (data) dst.set(target, data);
  const type = await src.contentType(part);
  if (type) {
    const ext = target.split(".").pop()!.toLowerCase();
    if (ext === "xml" || ext === "rels") await dst.setOverride(target, type);
    else await dst.ensureDefault(ext, type);
  }
  const out: Rel[] = [];
  for (const r of await src.rels(part)) {
    if (r.external) {
      out.push(r);
      continue;
    }
    const to = redirect(r, part);
    if (to === null) continue;
    out.push({ ...r, target: to ?? (await copyPart(src, dst, r.target, redirect, names, rename)) });
  }
  dst.setRels(target, out);
  return target;
}

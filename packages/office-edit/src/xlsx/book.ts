import { OfficePackage } from "../package";
import { colToNum, formatRef, parseRef, type CellPos } from "../refs";
import { attr, decodeXml, descendants, escapeAttr, escapeText, inner, kid, kids, parseXml, path, startTag, withAttr, type XmlNode } from "../xml";

// The workbook as the edit ops see it: sheets by name with their parts,
// shared strings, and cell reads and writes as splices on the sheet XML.

export const NS = {
  worksheet: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet",
  sharedStrings: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings",
};

export interface SheetInfo {
  name: string;
  part: string;
  rid: string;
  hidden: boolean;
}

export type CellInput = string | number | boolean | null;

export interface CellRead {
  ref: string;
  /** Display text: the shared or inline string, the number as written, or the cached formula value. */
  text: string;
  formula?: string;
  style: number;
}

export class Book {
  readonly pkg: OfficePackage;
  readonly workbookPart: string;
  private sst: string[] | null = null;

  constructor(pkg: OfficePackage) {
    this.pkg = pkg;
    this.workbookPart = pkg.mainPart();
  }

  get workbookXml(): string {
    return this.pkg.need(this.workbookPart);
  }

  sheets(): SheetInfo[] {
    const xml = this.workbookXml;
    const root = parseXml(xml);
    const rels = new Map(this.pkg.rels(this.workbookPart).map((r) => [r.id, r]));
    return descendants(root, "sheet").map((n) => {
      const rid = attr(xml, n, "r:id") ?? "";
      const rel = rels.get(rid);
      return {
        name: attr(xml, n, "name") ?? "",
        rid,
        part: rel ? OfficePackage.resolve(this.workbookPart, rel.target) : "",
        hidden: (attr(xml, n, "state") ?? "visible") !== "visible",
      };
    });
  }

  sheet(name: string): SheetInfo | undefined {
    const l = name.trim().toLowerCase();
    return this.sheets().find((s) => s.name.toLowerCase() === l);
  }

  // Shared strings -----------------------------------------------------------

  sstPart(): string | undefined {
    return this.pkg.related(this.workbookPart, "sharedStrings")[0]?.name;
  }

  strings(): string[] {
    if (this.sst) return this.sst;
    const part = this.sstPart();
    const xml = part ? this.pkg.text(part) : null;
    if (!xml) return (this.sst = []);
    const root = parseXml(xml);
    this.sst = descendants(root, "si").map((si) => richText(xml, si));
    return this.sst;
  }

  /** Index of a shared string, appended when new. Creates the part when the workbook has none. */
  addString(text: string): number {
    const strings = this.strings();
    const found = strings.indexOf(text);
    let part = this.sstPart();
    if (!part) {
      part = OfficePackage.resolve(this.workbookPart, "sharedStrings.xml");
      this.pkg.write(part, '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="0" uniqueCount="0"></sst>');
      this.pkg.addRel(this.workbookPart, NS.sharedStrings, "sharedStrings.xml");
      this.pkg.addOverride(part, "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml");
    }
    let xml = this.pkg.need(part);
    const count = Number(/\bcount="(\d+)"/.exec(xml)?.[1] ?? strings.length);
    if (found >= 0) {
      this.pkg.write(part, xml.replace(/\bcount="\d+"/, `count="${count + 1}"`));
      return found;
    }
    const space = /^\s|\s$/.test(text) ? ' xml:space="preserve"' : "";
    const si = `<si><t${space}>${escapeText(text)}</t></si>`;
    xml = xml.includes("</sst>") ? xml.replace(/<\/sst>\s*$/, `${si}</sst>`) : xml.replace(/<sst([^>]*)\/>/, `<sst$1>${si}</sst>`);
    xml = xml.replace(/\bcount="\d+"/, `count="${count + 1}"`).replace(/\buniqueCount="\d+"/, `uniqueCount="${strings.length + 1}"`);
    this.pkg.write(part, xml);
    strings.push(text);
    return strings.length - 1;
  }

  // Cells --------------------------------------------------------------------

  /** Every cell of a sheet with its display text, in sheet order. */
  cells(sheet: SheetInfo): CellRead[] {
    const xml = this.pkg.need(sheet.part);
    const root = parseXml(xml);
    const data = path(root, "worksheet", "sheetData");
    if (!data) return [];
    const out: CellRead[] = [];
    for (const row of kids(data, "row")) for (const c of kids(row, "c")) out.push(this.readCell(xml, c));
    return out;
  }

  readCell(xml: string, c: XmlNode): CellRead {
    const ref = attr(xml, c, "r") ?? "";
    const t = attr(xml, c, "t") ?? "n";
    const style = Number(attr(xml, c, "s") ?? 0);
    const f = kid(c, "f");
    const v = kid(c, "v");
    const vText = v ? decodeXml(inner(xml, v)) : "";
    let text = vText;
    if (t === "s") text = this.strings()[Number(vText)] ?? "";
    else if (t === "inlineStr") text = kid(c, "is") ? richText(xml, kid(c, "is")!) : "";
    else if (t === "b") text = vText === "1" ? "TRUE" : "FALSE";
    return { ref, text, style, ...(f ? { formula: decodeXml(inner(xml, f)) } : {}) };
  }
}

/** The text of an `<si>` or `<is>`: its `t` elements, skipping phonetic runs. */
export function richText(xml: string, n: XmlNode): string {
  let s = "";
  const walk = (x: XmlNode) => {
    for (const c of x.children) {
      if (c.local === "rPh" || c.local === "phoneticPr") continue;
      if (c.local === "t") s += decodeXml(inner(xml, c));
      else walk(c);
    }
  };
  walk(n);
  return s;
}

/** XML for a cell's value part: attributes `t` and the children after `<f>`. */
export function cellXml(ref: string, style: string | undefined, value: CellInput, book: Book, formula?: string, keepAttrs = ""): string {
  const s = style !== undefined && style !== "0" ? ` s="${style}"` : "";
  const extra = keepAttrs;
  if (formula !== undefined) return `<c r="${ref}"${s}${extra}><f>${escapeText(formula)}</f></c>`;
  if (value === null || value === "") return `<c r="${ref}"${s}${extra}/>`;
  if (typeof value === "number") return `<c r="${ref}"${s}${extra}><v>${Number.isFinite(value) ? String(value) : 0}</v></c>`;
  if (typeof value === "boolean") return `<c r="${ref}"${s}${extra} t="b"><v>${value ? 1 : 0}</v></c>`;
  return `<c r="${ref}"${s}${extra} t="s"><v>${book.addString(value)}</v></c>`;
}

/** Attributes of an existing cell to keep when its value is replaced (cm, vm, ph). */
export function keptCellAttrs(tag: string): string {
  const out: string[] = [];
  for (const m of tag.matchAll(/\s((?:cm|vm|ph))="([^"]*)"/g)) out.push(` ${m[1]}="${m[2]}"`);
  return out.join("");
}

/** Sorted insert position for a row or cell among siblings by a numeric key. */
export function insertAt<T extends XmlNode>(nodes: readonly T[], key: (n: T) => number, want: number, fallback: number): { at: number; existing?: T } {
  for (const n of nodes) {
    const k = key(n);
    if (k === want) return { at: n.start, existing: n };
    if (k > want) return { at: n.start };
  }
  return { at: fallback };
}

export function rowNumber(xml: string, row: XmlNode): number {
  return Number(attr(xml, row, "r") ?? 0);
}

export function cellPos(xml: string, c: XmlNode): CellPos {
  return parseRef(attr(xml, c, "r") ?? "A1") ?? { col: 1, row: 1 };
}

export { colToNum, escapeAttr, formatRef, startTag, withAttr };

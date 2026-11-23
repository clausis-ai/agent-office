import type { OfficePackage } from "../package";
import { attr, escapeAttr, inner, kid, kids, outer, parseXml, path, startTag, withAttr, type XmlNode } from "../xml";

// Cell style patches: a new cell format (xf) derived from the cell's current
// one, with only the asked-for parts changed. Fonts, fills, number formats
// and xfs are appended to styles.xml (an identical one is reused), so no
// other cell's look changes.

export interface StylePatch {
  bold?: boolean;
  italic?: boolean;
  /** Excel number format code, e.g. `#,##0.00` or `0.0%` or `yyyy-mm-dd`. */
  numberFormat?: string;
  /** Font colour, hex RRGGBB. */
  color?: string;
  /** Solid fill colour, hex RRGGBB. */
  fill?: string;
  align?: "left" | "center" | "right";
  wrap?: boolean;
}

const BUILTIN_FORMATS: Record<string, number> = {
  General: 0,
  "0": 1,
  "0.00": 2,
  "#,##0": 3,
  "#,##0.00": 4,
  "0%": 9,
  "0.00%": 10,
  "0.00E+00": 11,
  "mm-dd-yy": 14,
  "d-mmm-yy": 15,
  "h:mm": 20,
  "@": 49,
};

const DATE_BUILTINS = new Set([14, 15, 16, 17, 18, 19, 20, 21, 22, 45, 46, 47]);

export class Styles {
  private readonly pkg: OfficePackage;
  readonly part: string;

  constructor(pkg: OfficePackage, part: string) {
    this.pkg = pkg;
    this.part = part;
  }

  private get xml(): string {
    return this.pkg.need(this.part);
  }

  private list(name: string): { node: XmlNode | undefined; items: string[]; xml: string } {
    const xml = this.xml;
    const root = parseXml(xml);
    const node = path(root, "styleSheet", name);
    return { node, items: node ? node.children.map((c) => outer(xml, c)) : [], xml };
  }

  /** Appends an item to a collection (fonts, fills, cellXfs, ...), or reuses an identical one; returns its index. */
  append(collection: string, item: string, before: string[] = []): number {
    const { node, items, xml } = this.list(collection);
    const found = items.indexOf(item);
    if (found >= 0) return found;
    let next: string;
    if (node) {
      const tag = withAttr(startTag(xml, node), "count", String(items.length + 1));
      const body = node.selfClosing ? item : inner(xml, node) + item;
      const open = node.selfClosing ? tag.replace(/\s*\/>$/, ">") : tag;
      next = xml.slice(0, node.start) + `${open}${body}</${node.name}>` + xml.slice(node.end);
    } else {
      // Insert the collection before the first later sibling that exists, else at the end.
      const root = parseXml(xml);
      const sheet = path(root, "styleSheet")!;
      const prefix = sheet.name.includes(":") ? sheet.name.split(":")[0] + ":" : "";
      const after = before.map((b) => kid(sheet, b)).find(Boolean);
      const at = after ? after.start : sheet.closeStart;
      next = xml.slice(0, at) + `<${prefix}${collection} count="1">${item}</${prefix}${collection}>` + xml.slice(at);
    }
    this.pkg.write(this.part, next);
    return items.length;
  }

  item(collection: string, index: number): string | undefined {
    return this.list(collection).items[index];
  }

  /** numFmtId for a format code: built-in, existing custom, or a new custom one. */
  numFmtId(code: string): number {
    if (code in BUILTIN_FORMATS) return BUILTIN_FORMATS[code]!;
    const { items } = this.list("numFmts");
    let max = 163;
    for (const it of items) {
      const id = Number(/numFmtId="(\d+)"/.exec(it)?.[1] ?? 0);
      const c = /formatCode="([^"]*)"/.exec(it)?.[1];
      if (c !== undefined && c === escapeAttr(code)) return id;
      max = Math.max(max, id);
    }
    this.append("numFmts", `<numFmt numFmtId="${max + 1}" formatCode="${escapeAttr(code)}"/>`, ["fonts", "fills", "borders", "cellStyleXfs", "cellXfs"]);
    return max + 1;
  }

  /** True when the xf shows a date. */
  isDate(xfIndex: number): boolean {
    const xf = this.item("cellXfs", xfIndex);
    const id = Number(/numFmtId="(\d+)"/.exec(xf ?? "")?.[1] ?? 0);
    if (DATE_BUILTINS.has(id)) return true;
    if (id < 164) return false;
    const fmt = this.list("numFmts").items.find((it) => new RegExp(`numFmtId="${id}"`).test(it));
    const code = (/formatCode="([^"]*)"/.exec(fmt ?? "")?.[1] ?? "").replace(/"[^"]*"|\[[^\]]*\]/g, "");
    return /[dmy]/i.test(code) && !/^[#0.,%]+$/.test(code);
  }

  /** A new xf index: `base` with the patch applied. */
  patch(base: number, p: StylePatch): number {
    let xf = this.item("cellXfs", base) ?? this.item("cellXfs", 0) ?? '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>';
    if (p.bold !== undefined || p.italic !== undefined || p.color !== undefined) {
      const fontId = Number(/fontId="(\d+)"/.exec(xf)?.[1] ?? 0);
      let font = this.item("fonts", fontId) ?? "<font/>";
      if (font.endsWith("/>")) font = font.replace(/\s*\/>$/, "></font>");
      const set = (tag: string, on: boolean | undefined) => {
        if (on === undefined) return;
        font = font.replace(new RegExp(`<(\\w+:)?${tag}(\\s[^>]*)?/>`), "");
        // Schema order: b before i, both first.
        if (on) font = tag === "i" && /<(\w+:)?b\/>/.test(font) ? font.replace(/(<(?:\w+:)?b\/>)/, `$1<i/>`) : font.replace(/^(<(?:\w+:)?font\b[^>]*>)/, `$1<${tag}/>`);
      };
      set("b", p.bold);
      set("i", p.italic);
      if (p.color !== undefined) {
        font = font.replace(/<(\w+:)?color\b[^>]*\/>/, "");
        const at = font.search(/<(?:\w+:)?(name|family|charset|scheme)\b/);
        const color = `<color rgb="FF${p.color.toUpperCase()}"/>`;
        font = at >= 0 ? font.slice(0, at) + color + font.slice(at) : font.slice(0, font.lastIndexOf("</")) + color + font.slice(font.lastIndexOf("</"));
      }
      const id = this.append("fonts", font, ["fills", "borders", "cellStyleXfs", "cellXfs"]);
      xf = setXfAttr(xf, "fontId", String(id), "applyFont");
    }
    if (p.fill !== undefined) {
      const id = this.append("fills", `<fill><patternFill patternType="solid"><fgColor rgb="FF${p.fill.toUpperCase()}"/><bgColor indexed="64"/></patternFill></fill>`, ["borders", "cellStyleXfs", "cellXfs"]);
      xf = setXfAttr(xf, "fillId", String(id), "applyFill");
    }
    if (p.numberFormat !== undefined) {
      xf = setXfAttr(xf, "numFmtId", String(this.numFmtId(p.numberFormat)), "applyNumberFormat");
    }
    if (p.align !== undefined || p.wrap !== undefined) {
      const root = parseXml(xf);
      const node = root.children[0]!;
      const al = kid(node, "alignment");
      let tag = al ? startTag(xf, al) : "<alignment/>";
      if (p.align !== undefined) tag = withAttr(tag, "horizontal", p.align);
      if (p.wrap !== undefined) tag = withAttr(tag, "wrapText", p.wrap ? "1" : undefined);
      if (!tag.endsWith("/>") && al?.selfClosing === false) tag = tag + inner(xf, al) + `</${al.name}>`;
      if (al) xf = xf.slice(0, al.start) + tag + xf.slice(al.end);
      else if (node.selfClosing) xf = xf.replace(/\s*\/>$/, `>${tag}</${node.name}>`);
      else xf = xf.slice(0, node.openEnd) + tag + xf.slice(node.openEnd);
      xf = setXfAttr(xf, "applyAlignment", "1");
    }
    return this.append("cellXfs", xf, ["cellStyles", "dxfs", "tableStyles", "colors", "extLst"]);
  }
}

function setXfAttr(xf: string, name: string, value: string, apply?: string): string {
  const end = xf.indexOf(">");
  let tag = xf.slice(0, end + 1);
  tag = withAttr(tag, name, value);
  if (apply) tag = withAttr(tag, apply, "1");
  return tag + xf.slice(end + 1);
}

export function stylesPart(pkg: OfficePackage, workbookPart: string): string | undefined {
  return pkg.related(workbookPart, "styles")[0]?.name;
}

export { attr, kids };

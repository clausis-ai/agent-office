import { OfficeReadError } from "./zip";

// Just enough XML for reading text out of Office parts: entity decoding, a
// relationship map, and a light tree for the Word body, where tables nest.

const ENTITIES: Record<string, string> = { amp: "&", lt: "<", gt: ">", quot: '"', apos: "'" };

/** XML text with its five named entities and numeric references decoded. */
export function decodeXml(text: string): string {
  return text.replace(/&(#x[0-9a-f]+|#\d+|amp|lt|gt|quot|apos);/gi, (whole, ref: string) => {
    if (ref[0] === "#") {
      const code = ref[1] === "x" || ref[1] === "X" ? Number.parseInt(ref.slice(2), 16) : Number.parseInt(ref.slice(1), 10);
      return Number.isFinite(code) && code > 0 && code <= 0x10ffff ? String.fromCodePoint(code) : whole;
    }
    return ENTITIES[ref.toLowerCase()] ?? whole;
  });
}

/** The value of one attribute in a tag's source, decoded. */
export function attr(tag: string, name: string): string | undefined {
  const m = new RegExp(`\\s${name.replace(":", "\\:")}="([^"]*)"`).exec(tag);
  return m ? decodeXml(m[1]!) : undefined;
}

/** On/off attribute or element value: absent value means on; "0", "false", "off" mean off. */
export function isOn(value: string | undefined): boolean {
  return value === undefined || !/^(0|false|off)$/i.test(value);
}

/** Relationship id to target part path, resolved against the part's folder. */
export function relationships(relsXml: string | null, partPath: string): Map<string, { target: string; type: string }> {
  const out = new Map<string, { target: string; type: string }>();
  if (!relsXml) return out;
  const base = partPath.split("/").slice(0, -1);
  for (const m of relsXml.matchAll(/<Relationship\b[^>]*>/g)) {
    const id = attr(m[0], "Id");
    const target = attr(m[0], "Target");
    if (!id || !target || attr(m[0], "TargetMode") === "External") continue;
    out.set(id, { target: resolvePath(base, target), type: attr(m[0], "Type") ?? "" });
  }
  return out;
}

/** The rels part that belongs to a part: `xl/workbook.xml` -> `xl/_rels/workbook.xml.rels`. */
export function relsPathOf(partPath: string): string {
  const parts = partPath.split("/");
  const file = parts.pop();
  return [...parts, "_rels", `${file}.rels`].join("/");
}

function resolvePath(base: string[], target: string): string {
  const parts = target.startsWith("/") ? [] : [...base];
  for (const seg of target.replace(/^\//, "").split("/")) {
    if (seg === "..") parts.pop();
    else if (seg && seg !== ".") parts.push(seg);
  }
  return parts.join("/");
}

export interface XmlNode {
  name: string;
  /** The opening tag's source, for `attr`. */
  tag: string;
  children: XmlNode[];
  /** Text directly inside the element (entities decoded). */
  text: string;
}

/**
 * A light element tree. Comments, processing instructions and doctype are
 * skipped; text is kept per element. Enough for the Word body, not a general parser.
 */
/** Deepest element nesting parseTree accepts; real Word bodies stay far below it. */
export const MAX_XML_DEPTH = 1000;

export function parseTree(xml: string): XmlNode {
  const root: XmlNode = { name: "#root", tag: "", children: [], text: "" };
  const stack: XmlNode[] = [root];
  const token = /<!--[\s\S]*?-->|<\?[\s\S]*?\?>|<!\[CDATA\[([\s\S]*?)\]\]>|<![^>]*>|<(\/?)([A-Za-z_][\w:.-]*)([^>]*?)(\/?)>|([^<]+)/g;
  for (const m of xml.matchAll(token)) {
    const top = stack[stack.length - 1]!;
    if (m[1] !== undefined) {
      top.text += m[1];
    } else if (m[3]) {
      if (m[2] === "/") {
        // The matching open tag is almost always the top; searching from the
        // top keeps deeply nested parts linear (a full scan per close was quadratic).
        let open = stack.length - 1;
        while (open > 0 && stack[open]!.name !== m[3]) open--;
        if (open > 0) stack.length = open;
        continue;
      }
      const node: XmlNode = { name: m[3], tag: m[0], children: [], text: "" };
      top.children.push(node);
      if (m[5] !== "/") {
        // The readers walk the tree recursively; a crafted part nested this deep would overflow the stack.
        if (stack.length > MAX_XML_DEPTH) throw new OfficeReadError("corrupt", `XML nests deeper than ${MAX_XML_DEPTH} levels`);
        stack.push(node);
      }
    } else if (m[6] !== undefined) {
      top.text += decodeXml(m[6]);
    }
  }
  return root;
}

export function child(node: XmlNode, name: string): XmlNode | undefined {
  return node.children.find((c) => c.name === name);
}

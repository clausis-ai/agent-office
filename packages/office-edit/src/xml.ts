// A light XML tree with source offsets. Edits are made as splices on the
// original text, so every byte outside an edited element stays as it was
// (namespace prefixes, attribute order, whitespace, unknown extensions).

export interface XmlNode {
  /** Qualified name, e.g. `w:p`. */
  name: string;
  /** Local name, e.g. `p`. */
  local: string;
  /** Offset of `<`. */
  start: number;
  /** Offset after the start tag's `>`. */
  openEnd: number;
  /** Offset of the end tag's `<` (equals `openEnd` for a self-closing element). */
  closeStart: number;
  /** Offset after the element. */
  end: number;
  selfClosing: boolean;
  children: XmlNode[];
  parent: XmlNode | null;
}

const TOKEN = /<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<\?[\s\S]*?\?>|<!DOCTYPE[^>]*>|<(\/?)([A-Za-z_][\w.:-]*)((?:[^>"']|"[^"]*"|'[^']*')*?)(\/?)>/g;

/** Parses `xml` into a tree whose root is a synthetic document node. */
export function parseXml(xml: string): XmlNode {
  const root: XmlNode = { name: "#document", local: "#document", start: 0, openEnd: 0, closeStart: xml.length, end: xml.length, selfClosing: false, children: [], parent: null };
  let cur = root;
  TOKEN.lastIndex = 0;
  for (let m = TOKEN.exec(xml); m; m = TOKEN.exec(xml)) {
    const name = m[2];
    if (!name) continue;
    if (m[1]) {
      // End tag: close up to the matching open element.
      let n: XmlNode | null = cur;
      while (n && n !== root && n.name !== name) n = n.parent;
      if (!n || n === root) continue;
      n.closeStart = m.index;
      n.end = m.index + m[0].length;
      cur = n.parent!;
      continue;
    }
    const colon = name.indexOf(":");
    const node: XmlNode = {
      name,
      local: colon >= 0 ? name.slice(colon + 1) : name,
      start: m.index,
      openEnd: m.index + m[0].length,
      closeStart: m.index + m[0].length,
      end: m.index + m[0].length,
      selfClosing: m[4] === "/",
      children: [],
      parent: cur,
    };
    cur.children.push(node);
    if (!node.selfClosing) cur = node;
  }
  return root;
}

/** The start tag text of a node. */
export function startTag(xml: string, n: XmlNode): string {
  return xml.slice(n.start, n.openEnd);
}

export function outer(xml: string, n: XmlNode): string {
  return xml.slice(n.start, n.end);
}

export function inner(xml: string, n: XmlNode): string {
  return n.selfClosing ? "" : xml.slice(n.openEnd, n.closeStart);
}

/** An attribute's decoded value, by qualified or local name. */
export function attr(xml: string, n: XmlNode, name: string): string | undefined {
  const tag = startTag(xml, n);
  const re = new RegExp(`\\s(?:[\\w.-]+:)?${name.includes(":") ? name.split(":")[1] : name}\\s*=\\s*("([^"]*)"|'([^']*)')`);
  const exact = new RegExp(`\\s${name.replace(/[.]/g, "\\.")}\\s*=\\s*("([^"]*)"|'([^']*)')`);
  const m = exact.exec(tag) ?? (name.includes(":") ? null : re.exec(tag));
  if (!m) return undefined;
  return decodeXml(m[2] ?? m[3] ?? "");
}

/** The start tag with one attribute set (added when missing) or removed (`value` undefined). */
export function withAttr(tag: string, name: string, value: string | undefined): string {
  const re = new RegExp(`\\s${name.replace(/[.]/g, "\\.")}\\s*=\\s*("[^"]*"|'[^']*')`);
  if (value === undefined) return tag.replace(re, "");
  const text = ` ${name}="${escapeAttr(value)}"`;
  if (re.test(tag)) return tag.replace(re, text);
  return tag.replace(/\s*(\/?)>$/, `${text}$1>`);
}

/** Direct children with this local (or qualified) name. */
export function kids(n: XmlNode, name: string): XmlNode[] {
  return n.children.filter((c) => c.name === name || c.local === name);
}

export function kid(n: XmlNode, name: string): XmlNode | undefined {
  return n.children.find((c) => c.name === name || c.local === name);
}

/** Every descendant with this name, in document order. */
export function descendants(n: XmlNode, name: string, out: XmlNode[] = []): XmlNode[] {
  for (const c of n.children) {
    if (c.name === name || c.local === name) out.push(c);
    descendants(c, name, out);
  }
  return out;
}

/** First descendant along a path of names. */
export function path(n: XmlNode, ...names: string[]): XmlNode | undefined {
  let cur: XmlNode | undefined = n;
  for (const name of names) {
    cur = cur && kid(cur, name);
    if (!cur) return undefined;
  }
  return cur;
}

export function decodeXml(s: string): string {
  return s.replace(/&(#x[0-9a-fA-F]+|#\d+|lt|gt|amp|quot|apos);/g, (_, e: string) => {
    if (e === "lt") return "<";
    if (e === "gt") return ">";
    if (e === "amp") return "&";
    if (e === "quot") return '"';
    if (e === "apos") return "'";
    return String.fromCodePoint(e[1] === "x" ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10));
  });
}

/** Text content escaped for an element; strips characters XML 1.0 cannot hold. */
export function escapeText(s: string): string {
  return s
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]/g, "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");
}

export function escapeAttr(s: string): string {
  return escapeText(s).replace(/"/g, "&quot;");
}

export interface Splice {
  start: number;
  end: number;
  text: string;
}

/**
 * Applies splices to `xml`. Splices must not overlap; two inserts at the same
 * offset keep the order they were given in.
 */
export function applySplices(xml: string, splices: readonly Splice[]): string {
  const sorted = splices.map((s, i) => ({ ...s, i })).sort((a, b) => a.start - b.start || a.end - b.end || a.i - b.i);
  let out = "";
  let at = 0;
  for (const s of sorted) {
    if (s.start < at) throw new Error("Internal error: overlapping edits in one part");
    out += xml.slice(at, s.start) + s.text;
    at = s.end;
  }
  return out + xml.slice(at);
}

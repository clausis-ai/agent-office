import { attr, decodeXml } from "@vatsonai/office-read";

// Regex helpers over Office XML parts. Enough for style parts, where the
// elements we read do not nest in themselves (w:style, w:abstractNum,
// p:sldLayout placeholders, a:clrScheme). Not a general parser.

export { attr, decodeXml };

const esc = (name: string) => name.replace(/[.:]/g, (c) => `\\${c}`);

/** Every `<name ...>...</name>` or `<name .../>` element, as source text. */
export function elements(xml: string, name: string): string[] {
  const out: string[] = [];
  const re = new RegExp(`<${esc(name)}(?=[\\s/>])[^>]*?(?:/>|>[\\s\\S]*?</${esc(name)}>)`, "g");
  for (const m of xml.matchAll(re)) out.push(m[0]);
  return out;
}

/** The first element, or null. */
export function element(xml: string | null | undefined, name: string): string | null {
  if (!xml) return null;
  return elements(xml, name)[0] ?? null;
}

/** The opening tag of the first element (for its attributes), or null. */
export function openTag(xml: string | null | undefined, name: string): string | null {
  if (!xml) return null;
  const m = new RegExp(`<${esc(name)}(?=[\\s/>])[^>]*>`).exec(xml);
  return m ? m[0] : null;
}

/** An attribute of the first element of that name. */
export function attrOf(xml: string | null | undefined, name: string, attribute: string): string | undefined {
  const tag = openTag(xml, name);
  return tag ? attr(tag, attribute) : undefined;
}

/** A Word on/off property (`<w:b/>`, `<w:b w:val="0"/>`): true, false, or null when absent. */
export function onOff(xml: string | null | undefined, name: string): boolean | null {
  const tag = openTag(xml, name);
  if (!tag) return null;
  const v = attr(tag, "w:val");
  return v === undefined || !/^(0|false|off|none)$/i.test(v);
}

/** Concatenated `<w:t>` / `<a:t>` text of a fragment. */
export function runText(xml: string, tag: "w:t" | "a:t"): string {
  let out = "";
  const re = new RegExp(`<${esc(tag)}(?:\\s[^>]*)?>([^<]*)</${esc(tag)}>|<${esc(tag)}\\s*/>|<(?:w:tab|a:tab)\\s*/>|<(?:w:br|a:br)\\b[^>]*/?>`, "g");
  for (const m of xml.matchAll(re)) {
    if (m[1] !== undefined) out += decodeXml(m[1]);
    else if (/tab/.test(m[0])) out += "\t";
    else if (/br/.test(m[0])) out += " ";
  }
  return out;
}

/** A 6-digit upper-case hex colour, or null. */
export function hex(value: string | undefined | null): string | null {
  if (!value) return null;
  const v = value.replace(/^#/, "").toUpperCase();
  if (/^[0-9A-F]{8}$/.test(v)) return v.slice(2);
  return /^[0-9A-F]{6}$/.test(v) ? v : null;
}

export const round = (n: number, digits = 1) => {
  const f = 10 ** digits;
  return Math.round(n * f) / f;
};

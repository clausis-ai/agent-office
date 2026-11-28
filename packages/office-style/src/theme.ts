import type { Theme, ThemeColors } from "./profile";
import { attr, attrOf, element, hex, openTag } from "./xml";

// The DrawingML theme part (`ppt/theme/theme1.xml`, `word/theme/theme1.xml`,
// `xl/theme/theme1.xml`): the colour scheme and the major/minor fonts.

const SLOTS = ["dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink"] as const;

/** The theme's colours and fonts; null when the part is missing or has no colour scheme. */
export function readTheme(xml: string | null | undefined): Theme | null {
  const scheme = element(xml, "a:clrScheme");
  if (!xml || !scheme) return null;
  const colors = Object.fromEntries(SLOTS.map((slot) => [slot, schemeColor(element(scheme, `a:${slot}`))])) as ThemeColors;
  const major = attrOf(element(xml, "a:majorFont"), "a:latin", "typeface") ?? null;
  const minor = attrOf(element(xml, "a:minorFont"), "a:latin", "typeface") ?? null;
  const name = attrOf(xml, "a:theme", "name") ?? null;
  return { name, colors, fonts: { major: major || null, minor: minor || null } };
}

/** `<a:srgbClr val>` or `<a:sysClr lastClr>` inside a colour slot. */
function schemeColor(slot: string | null): string | null {
  if (!slot) return null;
  const srgb = openTag(slot, "a:srgbClr");
  if (srgb) return hex(attr(srgb, "val"));
  const sys = openTag(slot, "a:sysClr");
  if (sys) return hex(attr(sys, "lastClr")) ?? (attr(sys, "val") === "window" ? "FFFFFF" : attr(sys, "val") === "windowText" ? "000000" : null);
  return null;
}

/** Theme slot for a scheme colour name, through a colour map (`tx1` -> `dk1` by default). */
export function schemeSlot(name: string, clrMap?: Record<string, string>): string {
  const map = { bg1: "lt1", tx1: "dk1", bg2: "lt2", tx2: "dk2", ...clrMap };
  return (map as Record<string, string>)[name] ?? name;
}

/** The hex of a scheme colour name (`accent1`, `tx1`, `bg1` ...) in a theme. */
export function themeColor(theme: Theme | null, name: string, clrMap?: Record<string, string>): string | null {
  if (!theme) return null;
  const slot = schemeSlot(name, clrMap);
  return (theme.colors as Record<string, string | null>)[slot] ?? null;
}

/** A colour element's value (`a:srgbClr` or `a:schemeClr`, the first found in the fragment). */
export function drawingColor(fragment: string | null | undefined, theme: Theme | null, clrMap?: Record<string, string>): string | null {
  if (!fragment) return null;
  const m = /<a:(srgbClr|schemeClr|sysClr)\b[^>]*>/.exec(fragment);
  if (!m) return null;
  if (m[1] === "srgbClr") return hex(attr(m[0], "val"));
  if (m[1] === "sysClr") return hex(attr(m[0], "lastClr"));
  return themeColor(theme, attr(m[0], "val") ?? "", clrMap);
}

/** `<p:clrMap bg1="lt1" tx1="dk1" .../>` as a record. */
export function readClrMap(xml: string | null | undefined): Record<string, string> {
  const tag = openTag(xml, "p:clrMap");
  if (!tag) return {};
  const out: Record<string, string> = {};
  for (const m of tag.matchAll(/\s([a-zA-Z0-9]+)="([^"]*)"/g)) out[m[1]!] = m[2]!;
  return out;
}

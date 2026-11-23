import { posix } from "node:path";

export function decodeXml(s: string): string {
  return s
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#(\d+);/g, (_, d) => String.fromCodePoint(Number(d)))
    .replace(/&#x([0-9a-f]+);/gi, (_, h) => String.fromCodePoint(Number.parseInt(h, 16)))
    .replace(/&amp;/g, "&");
}

/** Resolves a relationship Target against the part that owns the .rels file. */
export function resolveTarget(sourcePart: string, target: string): string {
  if (target.startsWith("/")) return target.slice(1);
  return posix.normalize(posix.join(posix.dirname(sourcePart), target));
}

/** `ppt/slides/_rels/slide1.xml.rels` -> `ppt/slides/slide1.xml`; `_rels/.rels` -> `` (package root). */
export function relsSourcePart(relsPart: string): string {
  const dir = posix.dirname(posix.dirname(relsPart));
  const file = posix.basename(relsPart).replace(/\.rels$/, "");
  return dir === "." ? file : `${dir}/${file}`;
}

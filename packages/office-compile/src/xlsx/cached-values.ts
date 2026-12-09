import JSZip from "jszip";
import { decodeXml, escapeXml, sheetParts } from "./post-pass";

// Copies the formula results LibreOffice computed into our own package, so the
// file keeps the engine's serialization (charts, tables, styles) while every
// formula cell carries a real cached value. Viewers that do not calculate
// (previews, grid viewers, mail clients) then show numbers instead of zeros.

export interface Cached {
  /** Cell type attribute: "n" (number), "str", "b" or "e". */
  t: string;
  v: string;
}

const CELL_RE = /<(?:\w+:)?c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?c>)/g;

export function cachedFormulaValues(xml: string): Map<string, Cached> {
  const out = new Map<string, Cached>();
  for (const m of xml.matchAll(CELL_RE)) {
    const body = m[2];
    if (!(body && /<(?:\w+:)?f\b/.test(body))) continue;
    const ref = /\br="([^"]*)"/.exec(m[1])?.[1];
    const v = /<(?:\w+:)?v>([\s\S]*?)<\/(?:\w+:)?v>/.exec(body)?.[1];
    if (ref && v !== undefined) out.set(ref, { t: /\bt="([^"]*)"/.exec(m[1])?.[1] ?? "n", v: decodeXml(v) });
  }
  return out;
}

/** Returns `ours` with cached values from `recalculated`; counts the cells it filled. */
export async function copyCachedValues(
  ours: Uint8Array,
  recalculated: Uint8Array,
): Promise<{ bytes: Uint8Array; filled: number }> {
  const b = await JSZip.loadAsync(recalculated);
  const values = new Map<string, Map<string, Cached>>();
  for (const [name, part] of await sheetParts(b)) {
    values.set(name, cachedFormulaValues((await b.file(part)?.async("string")) ?? ""));
  }
  return writeCachedValues(ours, values);
}

/** Writes cached values (sheet name -> ref -> value) into the formula cells of `ours`. */
export async function writeCachedValues(
  ours: Uint8Array,
  values: ReadonlyMap<string, ReadonlyMap<string, Cached>>,
): Promise<{ bytes: Uint8Array; filled: number }> {
  const a = await JSZip.loadAsync(ours);
  let filled = 0;
  for (const [name, part] of await sheetParts(a)) {
    const sheetValues = values.get(name);
    if (!sheetValues || sheetValues.size === 0) continue;
    const xml = (await a.file(part)?.async("string")) ?? "";
    const next = xml.replace(
      // `<f t="array" ref="E1">` too: a dynamic-array formula (XLOOKUP, FILTER, UNIQUE) kept its 0.
      /<c r="([A-Z]+[0-9]+)"([^>]*)>(<f\b[^>]*>)([\s\S]*?)<\/f><v>[^<]*<\/v><\/c>/g,
      (whole, ref: string, attrs: string, open: string, f: string) => {
        const c = sheetValues.get(ref);
        if (!c) return whole;
        filled++;
        const rest = attrs.replace(/\s+t="[^"]*"/, "");
        const t = c.t === "n" ? "" : ` t="${c.t}"`;
        return `<c r="${ref}"${rest}${t}>${open}${f}</f><v>${escapeXml(c.v)}</v></c>`;
      },
    );
    a.file(part, next);
  }
  const bytes = await a.generateAsync({ type: "uint8array", compression: "DEFLATE", compressionOptions: { level: 6 } });
  return { bytes, filled };
}

/** Cached formula values of a package, by sheet name. */
export async function cachedValuesOf(bytes: Uint8Array): Promise<Map<string, Map<string, Cached>>> {
  const zip = await JSZip.loadAsync(bytes);
  const values = new Map<string, Map<string, Cached>>();
  for (const [name, part] of await sheetParts(zip)) values.set(name, cachedFormulaValues((await zip.file(part)?.async("string")) ?? ""));
  return values;
}

/**
 * A copy without cell notes (comments, their VML shapes and the sheet links to
 * them), for recalculation only: LibreOffice hangs on a note in the last row
 * and column, and the recalculated values do not depend on notes.
 */
export async function withoutNotes(bytes: Uint8Array): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes);
  const gone = Object.keys(zip.files).filter((n) => /^xl\/(?:comments\d+\.xml|drawings\/vmlDrawing\d+\.vml)$/.test(n));
  if (gone.length === 0) return bytes;
  for (const n of gone) zip.remove(n);
  for (const rels of Object.keys(zip.files).filter((n) => /^xl\/worksheets\/_rels\/sheet\d+\.xml\.rels$/.test(n))) {
    const xml = await zip.file(rels)!.async("string");
    const ids: string[] = [];
    const next = xml.replace(/<Relationship\b[^>]*\/>/g, (m) => {
      if (!/Target="[^"]*(?:comments\d+\.xml|vmlDrawing\d+\.vml)"/.test(m)) return m;
      ids.push(/Id="([^"]*)"/.exec(m)![1]!);
      return "";
    });
    if (!ids.length) continue;
    zip.file(rels, next);
    const sheet = rels.replace("_rels/", "").replace(/\.rels$/, "");
    const sx = await zip.file(sheet)?.async("string");
    if (sx) zip.file(sheet, sx.replace(/<legacyDrawing\b[^>]*\/>/g, ""));
  }
  const ct = await zip.file("[Content_Types].xml")!.async("string");
  zip.file("[Content_Types].xml", ct.replace(/<Override PartName="\/xl\/comments\d+\.xml"[^>]*\/>/g, ""));
  return zip.generateAsync({ type: "uint8array" });
}

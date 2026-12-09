import type { HiddenFlags, PartText } from "./types";
import { attr, decodeXml, relationships, relsPathOf } from "./xml";
import type { ZipArchive } from "./zip";

// Deck text: per slide in presentation order, one line per paragraph, table
// rows as cells joined by " | ", then the speaker notes. Hidden slides and
// comments are read too, and marked. A chart reads as one line with its title,
// categories and series values (up to 24 points each). Pictures give no text.

function paragraphs(xml: string): string[] {
  const out: string[] = [];
  let last = 0;
  for (const table of xml.matchAll(/<a:tbl\b[^>]*>([\s\S]*?)<\/a:tbl>/g)) {
    out.push(...lines(xml.slice(last, table.index)));
    for (const row of (table[1] ?? "").matchAll(/<a:tr\b[^>]*>([\s\S]*?)<\/a:tr>/g)) {
      const cells = [...(row[1] ?? "").matchAll(/<a:tc\b[^>]*>([\s\S]*?)<\/a:tc>/g)].map((c) => lines(c[1] ?? "").join("; "));
      if (cells.some(Boolean)) out.push(cells.join(" | "));
    }
    last = table.index + table[0].length;
  }
  out.push(...lines(xml.slice(last)));
  return out;
}

function lines(xml: string): string[] {
  // Slide-number and date fields print what the viewer computes; leave them out.
  const body = xml.replace(/<a:fld\b[^>]*type="(?:slidenum|datetime\d*)"[^>]*>[\s\S]*?<\/a:fld>/g, "");
  return [...body.matchAll(/<a:p(?:\s[^>]*)?>([\s\S]*?)<\/a:p>/g)]
    .map((p) => {
      let text = "";
      for (const m of (p[1] ?? "").matchAll(/<a:t(?:\s[^>]*)?>([\s\S]*?)<\/a:t>|<a:br\b[^>]*\/>/g)) {
        text += m[0].startsWith("<a:br") ? " " : decodeXml(m[1] ?? "");
      }
      return text.replace(/\s+/g, " ").trim();
    })
    .filter(Boolean);
}

/** Slide part paths in presentation order; falls back to file numbers. */
function slideOrder(zip: ZipArchive): string[] {
  const presentation = zip.text("ppt/presentation.xml") ?? "";
  const rels = relationships(zip.text("ppt/_rels/presentation.xml.rels"), "ppt/presentation.xml");
  const ordered = [...presentation.matchAll(/<p:sldId\b[^>]*>/g)]
    .map((m) => rels.get(attr(m[0], "r:id") ?? "")?.target)
    .filter((p): p is string => Boolean(p && zip.has(p)));
  if (ordered.length) return ordered;
  const num = (p: string) => Number(/(\d+)\.xml$/.exec(p)?.[1]);
  return zip.names.filter((p) => /^ppt\/slides\/slide\d+\.xml$/.test(p)).sort((a, b) => num(a) - num(b));
}

export function pptxText(zip: ZipArchive, opts: { includeHidden: boolean }): PartText {
  const flags: Partial<HiddenFlags> = {};
  const sections: string[] = [];
  slideOrder(zip).forEach((path, index) => {
    const xml = zip.text(path) ?? "";
    const hidden = /<p:sld\b[^>]*\bshow="(?:0|false)"/.test(xml);
    if (hidden) flags.slides = true;
    const rels = [...relationships(zip.text(relsPathOf(path)), path).values()];
    const comments = rels.filter((r) => /\/comments$|\/modernComment$|\/comment$/i.test(r.type)).flatMap((r) => commentTexts(zip.text(r.target) ?? ""));
    if (comments.length) flags.comments = true;
    if (hidden && !opts.includeHidden) return;

    const body = paragraphs(xml);
    for (const id of [...xml.matchAll(/<c:chart\b[^>]*\br:id="([^"]+)"/g)].map((m) => m[1]!)) {
      const target = relationships(zip.text(relsPathOf(path)), path).get(id)?.target;
      const line = target ? chartLine(zip.text(target) ?? "") : "";
      if (line) body.push(line);
    }
    const notesPart = rels.find((r) => /\/notesSlide$/.test(r.type))?.target;
    const notes = notesPart ? notesText(zip.text(notesPart) ?? "") : [];
    const out = [`[Slide ${index + 1}${hidden ? " (hidden)" : ""}]`, ...body];
    if (notes.length) out.push(`Notes: ${notes.join(" ")}`);
    if (opts.includeHidden) out.push(...comments.map((c) => `[Comment] ${c}`));
    if (out.length > 1) sections.push(out.join("\n"));
  });
  return { text: sections.join("\n\n"), truncated: false, flags };
}

/** Notes text without the slide image and slide-number placeholders. */
function notesText(xml: string): string[] {
  const shapes = [...xml.matchAll(/<p:sp>([\s\S]*?)<\/p:sp>/g)].map((m) => m[1] ?? "");
  return shapes.filter((s) => !/<p:ph\b[^>]*type="(?:sldImg|sldNum|dt|hdr|ftr)"/.test(s)).flatMap(lines);
}

/** Legacy (`p:text`) and modern (`a:t` in a comment body) comment texts. */
function commentTexts(xml: string): string[] {
  const legacy = [...xml.matchAll(/<p:text>([\s\S]*?)<\/p:text>/g)].map((m) => decodeXml(m[1] ?? ""));
  const modern = [...xml.matchAll(/<p188:cm\b[\s\S]*?<\/p188:cm>/g)].map((m) => lines(m[0]).join(" "));
  return [...legacy, ...modern].map((t) => t.replace(/\s+/g, " ").trim()).filter(Boolean);
}

const CHART_POINTS = 24;

/** "[Chart: title] Categories: a, b, c. Revenue: 1, 2, 3. Cost: 4, 5, 6." from the chart part's caches. */
export function chartLine(xml: string): string {
  if (!xml) return "";
  const plotArea = /<c:plotArea\b[\s\S]*?<\/c:plotArea>/.exec(xml)?.[0] ?? xml;
  const titleXml = /<c:title>([\s\S]*?)<\/c:title>/.exec(xml.replace(plotArea, ""))?.[1] ?? "";
  const title = lines(titleXml).join(" ");
  const kinds = [...plotArea.matchAll(/<c:(bar|line|pie|doughnut|area|scatter|radar|bubble|bar3D|line3D|pie3D|area3D)Chart>/g)].map((m) => m[1]!.replace("3D", ""));
  const series = [...plotArea.matchAll(/<c:ser>([\s\S]*?)<\/c:ser>/g)].map((m) => m[1] ?? "");
  if (!series.length) return title ? `[Chart: ${title}]` : "";
  const points = (part: string | undefined) => {
    if (!part) return [];
    const pts = [...part.matchAll(/<c:pt\b[^>]*idx="(\d+)"[^>]*>\s*<c:v>([\s\S]*?)<\/c:v>/g)].map((m) => [Number(m[1]), decodeXml(m[2] ?? "")] as const);
    const out: string[] = [];
    for (const [i, v] of pts) out[i] = v;
    return Array.from(out, (v) => v ?? "");
  };
  const cut = (values: string[]) => (values.length > CHART_POINTS ? `${values.slice(0, CHART_POINTS).join(", ")}, ... (${values.length} points)` : values.join(", "));
  const categories = points(/<c:(?:cat|xVal)>([\s\S]*?)<\/c:(?:cat|xVal)>/.exec(series[0]!)?.[1]);
  const parts = [`[Chart${kinds.length ? ` (${[...new Set(kinds)].join(" + ")})` : ""}${title ? `: ${title}` : ""}]`];
  if (categories.length) parts.push(`Categories: ${cut(categories)}.`);
  series.forEach((ser, i) => {
    const name = /<c:tx>[\s\S]*?<c:v>([\s\S]*?)<\/c:v>/.exec(ser)?.[1] ?? lines(/<c:tx>([\s\S]*?)<\/c:tx>/.exec(ser)?.[1] ?? "").join(" ");
    const values = points(/<c:(?:val|yVal)>([\s\S]*?)<\/c:(?:val|yVal)>/.exec(ser)?.[1]).map((v) => numberShort(v));
    parts.push(`${decodeXml(name || `Series ${i + 1}`)}: ${cut(values)}.`);
  });
  return parts.join(" ");
}

function numberShort(v: string): string {
  const n = Number(v);
  if (!v || !Number.isFinite(n)) return v;
  return String(Number(n.toPrecision(12)));
}

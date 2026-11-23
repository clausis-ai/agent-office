import type { HiddenFlags, PartText } from "./types";
import { attr, decodeXml, relationships, relsPathOf } from "./xml";
import type { ZipArchive } from "./zip";

// Deck text: per slide in presentation order, one line per paragraph, table
// rows as cells joined by " | ", then the speaker notes. Hidden slides and
// comments are read too, and marked. Pictures and charts give no text.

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

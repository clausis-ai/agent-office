import type { HiddenFlags, PartText } from "./types";
import { attr, child, isOn, parseTree, type XmlNode } from "./xml";
import type { ZipArchive } from "./zip";

// Word text: one paragraph per line with a blank line between, a table one
// line per row with cells joined by " | ". A cell merged across columns or down
// rows is written once and leaves empty cells where it spans, so each value
// stays in its column. A table inside a cell reads as that cell's text, its
// cells joined by ", " and its rows by "; ", so its separators never pass for
// the outer row's. Text formatted as hidden and comments are read too, and
// marked. Deleted revisions, field codes and the fallback copy of drawings are
// left out.

interface Walk {
  includeHidden: boolean;
  flags: Partial<HiddenFlags>;
  lists?: ListMarks;
}

export function docxText(zip: ZipArchive, opts: { includeHidden: boolean }): PartText {
  const walk: Walk = { includeHidden: opts.includeHidden, flags: {}, lists: listMarks(zip.text("word/numbering.xml")) };
  const xml = zip.text("word/document.xml") ?? "";
  const body = findBody(parseTree(xml));
  let text = body ? blockText(body, 0, walk) : "";

  const comments = commentTexts(zip.text("word/comments.xml"));
  if (comments.length) {
    walk.flags.comments = true;
    if (opts.includeHidden) text += `${comments.map((c) => `[Comment] ${c}`).join("\n")}\n`;
  }
  return { text: text.replace(/\n{3,}/g, "\n\n").trim(), truncated: false, flags: walk.flags };
}

function findBody(node: XmlNode): XmlNode | undefined {
  if (node.name === "w:body") return node;
  for (const c of node.children) {
    const hit = findBody(c);
    if (hit) return hit;
  }
  return undefined;
}

/** Elements whose content is never visible text. */
const SKIP = new Set(["w:del", "w:instrText", "w:delText", "mc:Fallback", "w:rPr", "w:pPr", "w:tcPr", "w:trPr", "w:tblPr", "w:tblGrid", "w:sectPr", "w:commentReference"]);

function blockText(node: XmlNode, depth: number, walk: Walk): string {
  if (SKIP.has(node.name)) return "";
  if (node.name === "w:tbl") return tableText(node, depth, walk);
  if (node.name === "w:p") return `${listMark(node, walk)}${paragraphText(node, walk)}\n\n`;
  return node.children.map((c) => blockText(c, depth, walk)).join("");
}

/** Per numbering id and level: the number format, and the running counters. */
type ListMarks = { formats: Map<string, string[]>; counters: Map<string, number[]> };

function listMarks(xml: string | null): ListMarks {
  const formats = new Map<string, string[]>();
  if (!xml) return { formats, counters: new Map() };
  const abstract = new Map<string, string[]>();
  for (const m of xml.matchAll(/<w:abstractNum\b[^>]*w:abstractNumId="(\d+)"[^>]*>([\s\S]*?)<\/w:abstractNum>/g)) {
    const levels: string[] = [];
    for (const lvl of (m[2] ?? "").matchAll(/<w:lvl\b[^>]*w:ilvl="(\d+)"[^>]*>([\s\S]*?)<\/w:lvl>/g)) {
      levels[Number(lvl[1])] = /<w:numFmt w:val="([^"]+)"/.exec(lvl[2] ?? "")?.[1] ?? "decimal";
    }
    abstract.set(m[1]!, levels);
  }
  for (const m of xml.matchAll(/<w:num\b[^>]*w:numId="(\d+)"[^>]*>([\s\S]*?)<\/w:num>/g)) {
    const id = /<w:abstractNumId w:val="(\d+)"/.exec(m[2] ?? "")?.[1];
    if (id && abstract.has(id)) formats.set(m[1]!, abstract.get(id)!);
  }
  return { formats, counters: new Map() };
}

/** "- " for a bullet, "3. " or "c. " for a numbered item, indented by level; "" outside lists. */
function listMark(p: XmlNode, walk: Walk): string {
  const numPr = child(child(p, "w:pPr") ?? p, "w:numPr");
  if (!numPr || !walk.lists) return "";
  const numId = attr(child(numPr, "w:numId")?.tag ?? "", "w:val");
  const level = Number(attr(child(numPr, "w:ilvl")?.tag ?? "", "w:val") ?? 0) || 0;
  const format = numId ? walk.lists.formats.get(numId)?.[level] : undefined;
  if (!numId || numId === "0" || !format || format === "none") return "";
  const indent = "  ".repeat(level);
  if (format === "bullet") return `${indent}- `;
  const counters = walk.lists.counters.get(numId) ?? [];
  counters[level] = (counters[level] ?? 0) + 1;
  counters.length = level + 1;
  walk.lists.counters.set(numId, counters);
  const n = counters[level]!;
  const label = format === "lowerLetter" ? letters(n) : format === "upperLetter" ? letters(n).toUpperCase() : String(n);
  return `${indent}${label}. `;
}

function letters(n: number): string {
  let out = "";
  for (let k = n; k > 0; k = Math.floor((k - 1) / 26)) out = String.fromCharCode(97 + ((k - 1) % 26)) + out;
  return out;
}

/** A paragraph's runs; hidden runs are wrapped in a mark (or dropped). Nested text boxes read inline. */
function paragraphText(p: XmlNode, walk: Walk): string {
  let out = "";
  let hidden = "";
  const flush = () => {
    if (hidden.trim()) out += `[hidden text: ${hidden.trim()}]`;
    hidden = "";
  };
  const visit = (node: XmlNode) => {
    if (SKIP.has(node.name)) return;
    if (node.name === "w:r") {
      const props = child(node, "w:rPr");
      const vanish = props && child(props, "w:vanish");
      const isHidden = Boolean(vanish && isOn(attr(vanish.tag, "w:val")));
      const text = runText(node, walk);
      if (isHidden && text) {
        walk.flags.text = true;
        if (walk.includeHidden) hidden += text;
        return;
      }
      flush();
      out += text;
      return;
    }
    if (node.name === "w:p") {
      flush();
      out += ` ${paragraphText(node, walk)} `;
      return;
    }
    node.children.forEach(visit);
  };
  p.children.forEach(visit);
  flush();
  return out.replace(/[  ]+\n/g, "\n").trim();
}

function runText(r: XmlNode, walk: Walk): string {
  let out = "";
  for (const c of r.children) {
    if (c.name === "w:t") out += c.text;
    else if (c.name === "w:tab") out += "\t";
    else if (c.name === "w:br" || c.name === "w:cr") out += "\n";
    else if (c.name === "w:noBreakHyphen") out += "-";
    else if (!SKIP.has(c.name) && c.children.length) {
      // Text boxes and content inside drawings: read their paragraphs.
      out += collectParagraphs(c, walk);
    }
  }
  return out;
}

function collectParagraphs(node: XmlNode, walk: Walk): string {
  if (SKIP.has(node.name)) return "";
  if (node.name === "w:p") return ` ${paragraphText(node, walk)} `;
  return node.children.map((c) => collectParagraphs(c, walk)).join("");
}

function tableText(table: XmlNode, depth: number, walk: Walk): string {
  const nested = depth > 0;
  const cellGap = nested ? ", " : " | ";
  const rowGap = nested ? "; " : "\n";
  const lines: string[] = [];
  for (const row of table.children.filter((c) => c.name === "w:tr")) {
    const cells: string[] = [];
    for (const cell of row.children.filter((c) => c.name === "w:tc")) {
      const props = child(cell, "w:tcPr");
      const span = Math.max(1, Number(attr(child(props ?? cell, "w:gridSpan")?.tag ?? "", "w:val") ?? 1) || 1);
      const vMerge = props ? child(props, "w:vMerge") : undefined;
      const continued = vMerge !== undefined && attr(vMerge.tag, "w:val") !== "restart";
      cells.push(continued ? "" : flat(cell.children.map((c) => blockText(c, depth + 1, walk)).join("")));
      for (let i = 1; i < span; i++) cells.push("");
    }
    while (cells.length && !cells[cells.length - 1]) cells.pop();
    if (cells.length) lines.push(cells.join(cellGap));
  }
  if (!lines.length) return "";
  return nested ? lines.join(rowGap) : `${lines.join(rowGap)}\n\n`;
}

/** A cell's paragraphs on one line, joined by "; ". */
function flat(text: string): string {
  return text
    .split(/\n+/)
    .map((line) => line.replace(/\s+/g, " ").trim())
    .filter(Boolean)
    .join("; ");
}

function commentTexts(xml: string | null): string[] {
  if (!xml) return [];
  const root = parseTree(xml);
  const out: string[] = [];
  const visit = (node: XmlNode) => {
    if (node.name === "w:comment") {
      const text = flat(node.children.map((c) => blockText(c, 1, { includeHidden: true, flags: {} })).join("\n"));
      if (text) out.push(text);
      return;
    }
    node.children.forEach(visit);
  };
  visit(root);
  return out;
}

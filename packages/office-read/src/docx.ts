import type { HiddenFlags, PartText } from "./types";
import { attr, child, isOn, parseTree, type XmlNode } from "./xml";
import type { ZipArchive } from "./zip";

// Word text: one paragraph per line with a blank line between, a table one
// line per row with cells joined by " | ". A cell merged across columns or down
// rows is written once and leaves empty cells where it spans, so each value
// stays in its column. A table inside a cell reads as that cell's text, its
// cells joined by ", " and its rows by "; ", so its separators never pass for
// the outer row's.
//
// Headings start with "#" marks ("## " for Heading 2; "# " for the title).
// List items carry the number Word shows ("2.1 ", "a) ", "- " for a bullet),
// worked out from the numbering part and the paragraph styles.
//
// Tracked changes stay visible as changes: inserted text reads {+like this+}
// and deleted text [-like this-]; a line at the end names who made them.
// Comments read where they are anchored: [Comment #3 by Ana (resolved) on
// "the text it marks": what it says; reply by Ben: ...]. Text formatted as
// hidden is marked. Field codes and the fallback copy of drawings are left out.

export interface DocxReadOptions {
  includeHidden: boolean;
  /** "marked" (default) shows insertions and deletions; "accepted" reads the text as if every change were accepted. */
  changes?: "marked" | "accepted";
}

interface Walk {
  includeHidden: boolean;
  marked: boolean;
  flags: Partial<HiddenFlags>;
  lists: Numbering;
  styles: Styles;
  comments: Map<string, CommentInfo>;
  /** Comment ids whose anchor is open, with the text read so far. */
  anchors: Map<string, string>;
  /** Comment ids already written into the text. */
  shown: Set<string>;
  changes: { ins: number; del: number; authors: Set<string> };
}

export function docxText(zip: ZipArchive, opts: DocxReadOptions): PartText {
  const walk: Walk = {
    includeHidden: opts.includeHidden,
    marked: (opts.changes ?? "marked") === "marked",
    flags: {},
    lists: numbering(zip.text("word/numbering.xml")),
    styles: styles(zip.text("word/styles.xml")),
    comments: comments(zip.text("word/comments.xml"), zip.text("word/commentsExtended.xml")),
    anchors: new Map(),
    shown: new Set(),
    changes: { ins: 0, del: 0, authors: new Set() },
  };
  const xml = zip.text("word/document.xml") ?? "";
  const body = findBody(parseTree(xml));
  let text = body ? blockText(body, 0, walk) : "";

  if (walk.comments.size) {
    walk.flags.comments = true;
    if (opts.includeHidden) {
      // Comments with no anchor in the body (or whose anchor was in a part not read).
      const rest = [...walk.comments.values()].filter((c) => !c.parent && !walk.shown.has(c.id));
      if (rest.length) text += `${rest.map((c) => commentMark(c, walk, undefined)).join("\n")}\n`;
    }
  }
  const { ins, del, authors } = walk.changes;
  if (walk.marked && ins + del) {
    const who = authors.size ? ` by ${[...authors].join(", ")}` : "";
    text += `\n[Tracked changes${who}: ${plural(ins, "insertion")} shown as {+...+}, ${plural(del, "deletion")} shown as [-...-]; none accepted yet]\n`;
  }
  return { text: text.replace(/\n{3,}/g, "\n\n").trim(), truncated: false, flags: walk.flags };
}

function plural(n: number, word: string): string {
  return `${n} ${word}${n === 1 ? "" : "s"}`;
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
const SKIP = new Set(["w:instrText", "mc:Fallback", "w:rPr", "w:pPr", "w:tcPr", "w:trPr", "w:tblPr", "w:tblGrid", "w:sectPr", "w:delInstrText"]);

function blockText(node: XmlNode, depth: number, walk: Walk): string {
  if (SKIP.has(node.name)) return "";
  if (node.name === "w:tbl") return tableText(node, depth, walk);
  if (node.name === "w:p") {
    const body = paragraphText(node, walk);
    if (walk.marked) {
      walk.changes.ins += (body.match(/\{\+/g) ?? []).length;
      walk.changes.del += (body.match(/\[-/g) ?? []).length;
    }
    // Accepted, a paragraph deleted as a whole is gone: no line, no number.
    if (!walk.marked && !body && paragraphMarkDeleted(node)) return "";
    const heading = depth === 0 && body ? headingMark(node, walk) : "";
    return `${heading}${listMark(node, walk)}${body}\n\n`;
  }
  // Insertions and deletions can wrap whole rows or paragraphs' runs at block level.
  return node.children.map((c) => blockText(c, depth, walk)).join("");
}

function paragraphMarkDeleted(p: XmlNode): boolean {
  const rPr = child(child(p, "w:pPr") ?? p, "w:rPr");
  return Boolean(rPr && child(rPr, "w:del"));
}

// ---- styles: headings and numbering that come from a paragraph style

interface StyleInfo {
  basedOn?: string;
  /** 0 for the title, 1-9 for heading levels. */
  heading?: number;
  numId?: string;
  ilvl?: number;
}
type Styles = Map<string, StyleInfo>;

function styles(xml: string | null): Styles {
  const out: Styles = new Map();
  if (!xml) return out;
  for (const m of xml.matchAll(/<w:style\b([^>]*)>([\s\S]*?)<\/w:style>/g)) {
    const head = m[1] ?? "";
    const body = m[2] ?? "";
    if (!/w:type="paragraph"/.test(head)) continue;
    const id = /w:styleId="([^"]+)"/.exec(head)?.[1];
    if (!id) continue;
    const info: StyleInfo = {};
    const name = /<w:name w:val="([^"]+)"/.exec(body)?.[1]?.toLowerCase() ?? "";
    const outline = /<w:outlineLvl w:val="(\d)"/.exec(body)?.[1];
    if (name === "title") info.heading = 0;
    else if (/^heading [1-9]$/.test(name)) info.heading = Number(name.slice(8));
    else if (outline !== undefined && Number(outline) < 9) info.heading = Number(outline) + 1;
    const basedOn = /<w:basedOn w:val="([^"]+)"/.exec(body)?.[1];
    if (basedOn) info.basedOn = basedOn;
    const numPr = /<w:numPr>([\s\S]*?)<\/w:numPr>/.exec(body)?.[1];
    if (numPr) {
      const numId = /<w:numId w:val="(\d+)"/.exec(numPr)?.[1];
      const ilvl = /<w:ilvl w:val="(\d+)"/.exec(numPr)?.[1];
      if (numId) info.numId = numId;
      if (ilvl) info.ilvl = Number(ilvl);
    }
    out.set(id, info);
  }
  return out;
}

/** A style property, following basedOn (a few steps at most; loops end). */
function styleProp<K extends keyof StyleInfo>(styles: Styles, id: string | undefined, key: K): StyleInfo[K] | undefined {
  for (let i = 0, at = id; at && i < 10; i++) {
    const s = styles.get(at);
    if (!s) return undefined;
    if (s[key] !== undefined) return s[key];
    at = s.basedOn;
  }
  return undefined;
}

function styleOf(p: XmlNode): string | undefined {
  const pPr = child(p, "w:pPr");
  return pPr ? attr(child(pPr, "w:pStyle")?.tag ?? "", "w:val") : undefined;
}

/** "# " for the title and Heading 1, "## " for Heading 2 and so on; "" for body text. */
function headingMark(p: XmlNode, walk: Walk): string {
  const pPr = child(p, "w:pPr");
  const own = pPr ? attr(child(pPr, "w:outlineLvl")?.tag ?? "", "w:val") : undefined;
  let level = own !== undefined && Number(own) < 9 ? Number(own) + 1 : styleProp(walk.styles, styleOf(p), "heading");
  if (level === undefined) return "";
  if (level === 0) level = 1;
  return `${"#".repeat(Math.min(level, 6))} `;
}

// ---- numbering

interface Level {
  format: string;
  text: string;
  start: number;
}
interface Numbering {
  /** abstractNum id -> levels */
  abstract: Map<string, Level[]>;
  /** num id -> abstractNum id and its start overrides */
  nums: Map<string, { abstractId: string; starts: Map<number, number> }>;
  /** Running counters per abstractNum (Word continues a list across num ids that share one). */
  counters: Map<string, number[]>;
  /** num ids whose start overrides have been applied. */
  started: Set<string>;
}

function numbering(xml: string | null): Numbering {
  const out: Numbering = { abstract: new Map(), nums: new Map(), counters: new Map(), started: new Set() };
  if (!xml) return out;
  for (const m of xml.matchAll(/<w:abstractNum\b[^>]*w:abstractNumId="(\d+)"[^>]*>([\s\S]*?)<\/w:abstractNum>/g)) {
    const levels: Level[] = [];
    for (const lvl of (m[2] ?? "").matchAll(/<w:lvl\b[^>]*w:ilvl="(\d+)"[^>]*>([\s\S]*?)<\/w:lvl>/g)) {
      const body = lvl[2] ?? "";
      const level = Number(lvl[1]);
      levels[level] = {
        format: /<w:numFmt w:val="([^"]+)"/.exec(body)?.[1] ?? "decimal",
        text: decodeAttr(/<w:lvlText w:val="([^"]*)"/.exec(body)?.[1]) ?? `%${level + 1}.`,
        start: Number(/<w:start w:val="(\d+)"/.exec(body)?.[1] ?? 1),
      };
    }
    out.abstract.set(m[1]!, levels);
  }
  for (const m of xml.matchAll(/<w:num\b[^>]*w:numId="(\d+)"[^>]*>([\s\S]*?)<\/w:num>/g)) {
    const body = m[2] ?? "";
    const abstractId = /<w:abstractNumId w:val="(\d+)"/.exec(body)?.[1];
    if (!abstractId) continue;
    const starts = new Map<number, number>();
    for (const o of body.matchAll(/<w:lvlOverride\b[^>]*w:ilvl="(\d+)"[^>]*>([\s\S]*?)<\/w:lvlOverride>/g)) {
      const start = /<w:startOverride w:val="(\d+)"/.exec(o[2] ?? "")?.[1];
      if (start) starts.set(Number(o[1]), Number(start));
    }
    out.nums.set(m[1]!, { abstractId, starts });
  }
  return out;
}

const ENTITIES: Record<string, string> = { amp: "&", lt: "<", gt: ">", quot: '"', apos: "'" };

function decodeAttr(value: string | undefined): string | undefined {
  return value === undefined ? undefined : value.replace(/&(amp|lt|gt|quot|apos);/g, (_m, e: string) => ENTITIES[e] ?? _m);
}

/** The number or bullet Word shows before a list paragraph, indented by level; "" outside lists. */
function listMark(p: XmlNode, walk: Walk): string {
  const pPr = child(p, "w:pPr");
  const numPr = pPr ? child(pPr, "w:numPr") : undefined;
  const style = styleOf(p);
  const numId = (numPr && attr(child(numPr, "w:numId")?.tag ?? "", "w:val")) ?? styleProp(walk.styles, style, "numId");
  const ilvlRaw = numPr ? attr(child(numPr, "w:ilvl")?.tag ?? "", "w:val") : undefined;
  const level = Math.min(8, Math.max(0, Number(ilvlRaw ?? styleProp(walk.styles, style, "ilvl") ?? 0) || 0));
  if (!numId || numId === "0") return "";
  const num = walk.lists.nums.get(numId);
  const levels = num ? walk.lists.abstract.get(num.abstractId) : undefined;
  const def = levels?.[level];
  if (!num || !levels || !def || def.format === "none") return "";
  const indent = "  ".repeat(level);
  if (def.format === "bullet") return `${indent}- `;

  const counters = walk.lists.counters.get(num.abstractId) ?? [];
  if (!walk.lists.started.has(numId)) {
    walk.lists.started.add(numId);
    if (num.starts.size) {
      for (const [l, start] of num.starts) counters[l] = start - 1;
      counters.length = Math.max(counters.length, ...num.starts.keys()) + 1;
    }
  }
  counters[level] = counters[level] === undefined ? (def.start ?? 1) : counters[level]! + 1;
  // Deeper levels start again under a new item.
  counters.length = level + 1;
  // Shallower levels never used yet count from their start.
  for (let l = 0; l < level; l++) if (counters[l] === undefined) counters[l] = levels[l]?.start ?? 1;
  walk.lists.counters.set(num.abstractId, counters);

  const label = def.text.replace(/%([1-9])/g, (_, d: string) => {
    const l = Number(d) - 1;
    return formatNumber(counters[l] ?? levels[l]?.start ?? 1, levels[l]?.format ?? "decimal");
  });
  return `${indent}${label.trim() || formatNumber(counters[level]!, def.format)} `;
}

function formatNumber(n: number, format: string): string {
  switch (format) {
    case "lowerLetter":
      return letters(n);
    case "upperLetter":
      return letters(n).toUpperCase();
    case "lowerRoman":
      return roman(n).toLowerCase();
    case "upperRoman":
      return roman(n);
    case "decimalZero":
      return n < 10 ? `0${n}` : String(n);
    case "bullet":
      return "-";
    default:
      return String(n);
  }
}

function letters(n: number): string {
  if (n <= 0) return String(n);
  // Word repeats the letter after z: aa, bb, ...
  const ch = String.fromCharCode(97 + ((n - 1) % 26));
  return ch.repeat(Math.floor((n - 1) / 26) + 1);
}

function roman(n: number): string {
  if (n <= 0 || n >= 4000) return String(n);
  const table: [number, string][] = [
    [1000, "M"], [900, "CM"], [500, "D"], [400, "CD"], [100, "C"], [90, "XC"],
    [50, "L"], [40, "XL"], [10, "X"], [9, "IX"], [5, "V"], [4, "IV"], [1, "I"],
  ];
  let out = "";
  let k = n;
  for (const [v, s] of table) while (k >= v) (out += s), (k -= v);
  return out;
}

// ---- comments

interface CommentInfo {
  id: string;
  author?: string;
  text: string;
  resolved: boolean;
  parent?: string;
  replies: CommentInfo[];
}

function comments(xml: string | null, extendedXml: string | null): Map<string, CommentInfo> {
  const out = new Map<string, CommentInfo>();
  if (!xml) return out;
  const byPara = new Map<string, CommentInfo>();
  const root = parseTree(xml);
  const visit = (node: XmlNode) => {
    if (node.name === "w:comment") {
      const id = attr(node.tag, "w:id") ?? String(out.size);
      const plain: Walk = emptyWalk();
      const text = flat(node.children.map((c) => blockText(c, 1, plain)).join("\n"));
      const info: CommentInfo = { id, text, resolved: false, replies: [] };
      const author = attr(node.tag, "w:author");
      if (author) info.author = author;
      out.set(id, info);
      const paras = node.children.filter((c) => c.name === "w:p");
      const last = paras[paras.length - 1];
      const paraId = last ? attr(last.tag, "w14:paraId") : undefined;
      if (paraId) byPara.set(paraId, info);
      return;
    }
    node.children.forEach(visit);
  };
  visit(root);
  if (extendedXml) {
    for (const m of extendedXml.matchAll(/<w15:commentEx\b[^>]*>/g)) {
      const info = byPara.get(attr(m[0], "w15:paraId") ?? "");
      if (!info) continue;
      if (attr(m[0], "w15:done") === "1") info.resolved = true;
      const parent = byPara.get(attr(m[0], "w15:paraIdParent") ?? "");
      if (parent && parent !== info) {
        info.parent = parent.id;
        parent.replies.push(info);
      }
    }
  }
  return out;
}

function emptyWalk(): Walk {
  return {
    includeHidden: true,
    marked: false,
    flags: {},
    lists: { abstract: new Map(), nums: new Map(), counters: new Map(), started: new Set() },
    styles: new Map(),
    comments: new Map(),
    anchors: new Map(),
    shown: new Set(),
    changes: { ins: 0, del: 0, authors: new Set() },
  };
}

const ANCHOR_MAX = 120;

function commentMark(c: CommentInfo, walk: Walk, anchor: string | undefined): string {
  walk.shown.add(c.id);
  const by = c.author ? ` by ${c.author}` : "";
  const state = c.resolved ? " (resolved)" : "";
  const on = anchor?.trim() ? ` on "${clip(anchor.replace(/\s+/g, " ").trim())}"` : "";
  const replies = c.replies.map((r) => {
    walk.shown.add(r.id);
    return `; reply${r.author ? ` by ${r.author}` : ""}: ${r.text}`;
  });
  return `[Comment #${c.id}${by}${state}${on}: ${c.text}${replies.join("")}]`;
}

function clip(text: string): string {
  return text.length > ANCHOR_MAX ? `${text.slice(0, ANCHOR_MAX - 1).trimEnd()}…` : text;
}

// ---- paragraphs and runs

/** A paragraph's runs; tracked changes and comments marked, hidden runs wrapped in a mark (or dropped). Nested text boxes read inline. */
function paragraphText(p: XmlNode, walk: Walk): string {
  let out = "";
  let hidden = "";
  const emit = (text: string) => {
    out += text;
    for (const [id, sofar] of walk.anchors) walk.anchors.set(id, sofar + text);
  };
  const flush = () => {
    if (hidden.trim()) emit(`[hidden text: ${hidden.trim()}]`);
    hidden = "";
  };
  const showComment = (id: string | undefined) => {
    if (!id || !walk.includeHidden || walk.shown.has(id)) return;
    const c = walk.comments.get(id);
    if (!c || c.parent) return;
    const anchor = walk.anchors.get(id);
    walk.anchors.delete(id);
    flush();
    out += ` ${commentMark(c, walk, anchor)}`;
  };
  // Text of a tracked change: runs read as usual, deleted text from w:delText.
  const changeText = (node: XmlNode): string => {
    let text = "";
    const inner = (n: XmlNode) => {
      if (SKIP.has(n.name)) return;
      if (n.name === "w:delText" || n.name === "w:t") text += n.text;
      else if (n.name === "w:tab") text += "\t";
      else if (n.name === "w:br" || n.name === "w:cr") text += "\n";
      else n.children.forEach(inner);
    };
    node.children.forEach(inner);
    return text;
  };
  const visit = (node: XmlNode) => {
    if (SKIP.has(node.name)) return;
    switch (node.name) {
      case "w:ins":
      case "w:moveTo": {
        const text = changeText(node);
        if (!text) return;
        flush();
        if (walk.marked) {
          noteAuthor(walk, node);
          emit(`{+${text}+}`);
        } else emit(text);
        return;
      }
      case "w:del":
      case "w:moveFrom": {
        const text = changeText(node);
        if (!text || !walk.marked) return;
        flush();
        noteAuthor(walk, node);
        emit(`[-${text}-]`);
        return;
      }
      case "w:commentRangeStart": {
        const id = attr(node.tag, "w:id");
        if (id && walk.comments.has(id)) walk.anchors.set(id, "");
        return;
      }
      case "w:commentRangeEnd":
        showComment(attr(node.tag, "w:id"));
        return;
      case "w:r": {
        const ref = child(node, "w:commentReference");
        const props = child(node, "w:rPr");
        const vanish = props && child(props, "w:vanish");
        const isHidden = Boolean(vanish && isOn(attr(vanish.tag, "w:val")));
        const text = runText(node, walk);
        if (isHidden && text) {
          walk.flags.text = true;
          if (walk.includeHidden) hidden += text;
        } else if (text) {
          flush();
          emit(text);
        }
        if (ref) showComment(attr(ref.tag, "w:id"));
        return;
      }
      case "w:p":
        flush();
        out += ` ${paragraphText(node, walk)} `;
        return;
      default:
        node.children.forEach(visit);
    }
  };
  p.children.forEach(visit);
  flush();
  // An anchor that runs on into the next paragraph reads as one line of text.
  for (const [id, sofar] of walk.anchors) walk.anchors.set(id, `${sofar} `);
  // Neighbouring changes of one kind read as one: [-a-][-b-] -> [-ab-].
  out = out.replace(/-\]\[-/g, "").replace(/\+\}\{\+/g, "");
  return out.replace(/[  ]+\n/g, "\n").trim();
}

function noteAuthor(walk: Walk, node: XmlNode): void {
  const author = attr(node.tag, "w:author");
  if (author) walk.changes.authors.add(author);
}

function runText(r: XmlNode, walk: Walk): string {
  let out = "";
  for (const c of r.children) {
    if (c.name === "w:t") out += c.text;
    else if (c.name === "w:tab") out += "\t";
    else if (c.name === "w:br" || c.name === "w:cr") out += "\n";
    else if (c.name === "w:noBreakHyphen") out += "-";
    else if (c.name === "w:delText" || c.name === "w:commentReference") continue;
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

// ---- tables

function tableText(table: XmlNode, depth: number, walk: Walk): string {
  const nested = depth > 0;
  const cellGap = nested ? ", " : " | ";
  const rowGap = nested ? "; " : "\n";
  const lines: string[] = [];
  for (const row of table.children.filter((c) => c.name === "w:tr")) {
    const trPr = child(row, "w:trPr");
    const rowChange = walk.marked && trPr ? (child(trPr, "w:ins") ? "ins" : child(trPr, "w:del") ? "del" : undefined) : undefined;
    if (!walk.marked && trPr && child(trPr, "w:del")) continue;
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
    if (!cells.length) continue;
    const line = cells.join(cellGap);
    if (rowChange) {
      // The cell text already carries {+...+} or [-...-]; say the whole row changed.
      lines.push(`${line} ${rowChange === "ins" ? "(row inserted)" : "(row deleted)"}`);
    } else lines.push(line);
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

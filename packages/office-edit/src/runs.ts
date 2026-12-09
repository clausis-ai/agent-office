import { decodeXml, escapeText, inner, startTag, type Splice, type XmlNode } from "./xml";

// Text replacement that keeps run formatting, for WordprocessingML (`w:`) and
// DrawingML (`a:`) paragraphs. A paragraph's text is the join of its runs;
// a match may span runs (Word splits text at spell checks, edits and
// bookmarks). The replacement takes the formatting of the run where the match
// starts; every other run keeps its own. Drawings, fields and other objects
// inside runs are never matched or removed.

export interface Dialect {
  kind: "w" | "a";
  /** Elements whose runs belong to the paragraph (hyperlinks, inserted text, ...). */
  containers: ReadonlySet<string>;
}

export const WORD: Dialect = {
  kind: "w",
  containers: new Set(["hyperlink", "ins", "smartTag", "customXml", "sdt", "sdtContent", "fldSimple", "moveTo", "dir", "bdo"]),
};

export const DRAWING: Dialect = { kind: "a", containers: new Set() };

/** An object in the text that is never matched. */
const OBJECT = "￼";

interface Item {
  node: XmlNode;
  /** Text, or `\t`/`\n` for tab and break, or OBJECT. */
  text: string;
  isText: boolean;
}

interface Run {
  node: XmlNode;
  rPr?: XmlNode;
  items: Item[];
  /** Paragraph-level break (DrawingML `a:br`) or field: one item, not a run. */
  standalone?: boolean;
}

export interface ParagraphText {
  text: string;
  runs: Run[];
  /** For each character: run index and item index and offset in the item. */
  at: { run: number; item: number; offset: number }[];
}

function runItems(xml: string, run: XmlNode, d: Dialect): { rPr?: XmlNode; items: Item[] } {
  let rPr: XmlNode | undefined;
  const items: Item[] = [];
  for (const c of run.children) {
    if (c.local === "rPr") rPr = c;
    else if (c.local === "t") items.push({ node: c, text: decodeXml(inner(xml, c)), isText: true });
    else if (d.kind === "w" && c.local === "tab") items.push({ node: c, text: "\t", isText: false });
    else if (d.kind === "w" && (c.local === "br" || c.local === "cr")) items.push({ node: c, text: "\n", isText: false });
    else if (d.kind === "w" && c.local === "noBreakHyphen") items.push({ node: c, text: "-", isText: false });
    else if (d.kind === "w" && c.local === "softHyphen") continue;
    else if (c.local === "delText" || c.local === "lastRenderedPageBreak") continue;
    else items.push({ node: c, text: OBJECT, isText: false });
  }
  return { rPr, items };
}

/** The runs of a paragraph and its text. Deleted text (tracked) is left out. */
export function paragraphText(xml: string, p: XmlNode, d: Dialect): ParagraphText {
  const runs: Run[] = [];
  const walk = (n: XmlNode) => {
    for (const c of n.children) {
      if (c.local === "r") {
        const { rPr, items } = runItems(xml, c, d);
        runs.push({ node: c, rPr, items });
      } else if (d.kind === "a" && c.local === "br") runs.push({ node: c, items: [{ node: c, text: "\n", isText: false }], standalone: true });
      else if (d.kind === "a" && c.local === "fld") runs.push({ node: c, items: [{ node: c, text: OBJECT, isText: false }], standalone: true });
      else if (d.containers.has(c.local)) walk(c);
    }
  };
  walk(p);
  let text = "";
  const at: ParagraphText["at"] = [];
  runs.forEach((r, ri) =>
    r.items.forEach((it, ii) => {
      for (let o = 0; o < it.text.length; o++) at.push({ run: ri, item: ii, offset: o });
      text += it.text;
    }),
  );
  return { text, runs, at };
}

export interface Match {
  start: number;
  end: number;
  replacement: string;
}

export interface TrackInfo {
  author: string;
  date: string;
  nextId: () => number;
}

export interface ReplaceOptions {
  track?: TrackInfo;
  /**
   * Changes the formatting of the run that receives the replacement (e.g. drop
   * a placeholder look). `around` is the formatting of the nearest text run
   * before it in the paragraph (else after it), or undefined when it has none.
   */
  restyle?: (rPr: string, around?: string) => string;
}

/** Finds matches of `find` in text; skips ones that would cut through an object. */
export function findAll(text: string, find: string | RegExp, replace: (m: RegExpExecArray) => string, matchCase = true): Match[] {
  const re = typeof find === "string" ? new RegExp(find.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"), matchCase ? "g" : "gi") : new RegExp(find.source, find.flags.includes("g") ? find.flags : `${find.flags}g`);
  const out: Match[] = [];
  for (let m = re.exec(text); m; m = re.exec(text)) {
    if (m[0].length === 0) {
      re.lastIndex++;
      continue;
    }
    if (m[0].includes(OBJECT)) continue;
    out.push({ start: m.index, end: m.index + m[0].length, replacement: replace(m) });
  }
  return out;
}

const attrsW = (t: TrackInfo) => `w:id="${t.nextId()}" w:author="${escapeText(t.author).replace(/"/g, "&quot;")}" w:date="${t.date}"`;

const WORD_CHAR = /[\p{L}\p{N}_]/u;

/**
 * A match cut down to the part that changes: text the match and its
 * replacement share at the start and the end stays as it is, in its own
 * formatting ("8:00 am" to "5:00 am" changes only the "8"). With `words`, the
 * changed part grows to whole words, as a reviewer expects in a redline.
 * Null when the replacement is the same text.
 */
export function narrowMatch(text: string, m: Match, words: boolean): Match | null {
  const old = text.slice(m.start, m.end);
  const rep = m.replacement;
  if (old === rep) return null;
  let p = 0;
  const max = Math.min(old.length, rep.length);
  while (p < max && old[p] === rep[p]) p++;
  let q = 0;
  while (q < max - p && old[old.length - 1 - q] === rep[rep.length - 1 - q]) q++;
  if (words) {
    while (p > 0 && (WORD_CHAR.test(old[p - 1]!) && (WORD_CHAR.test(old[p] ?? "") || WORD_CHAR.test(rep[p] ?? "")))) p--;
    while (q > 0 && (WORD_CHAR.test(old[old.length - q]!) && (WORD_CHAR.test(old[old.length - q - 1] ?? "") || WORD_CHAR.test(rep[rep.length - q - 1] ?? "")))) q--;
  }
  return { start: m.start + p, end: m.end - q, replacement: rep.slice(p, rep.length - q) };
}

/**
 * The changes that turn `old` into `next`, word by word, as matches on `old`:
 * kept words are not touched, so a redline marks only what changed. Null when
 * the texts share too little for that to read better than one replacement.
 */
export function wordChanges(old: string, next: string): Match[] | null {
  const tokens = (s: string) => s.match(/\s+|[\p{L}\p{N}_]+|[^\s\p{L}\p{N}_]/gu) ?? [];
  const a = tokens(old);
  const b = tokens(next);
  if (!a.length || a.length * b.length > 4_000_000) return null;
  // Longest common subsequence of tokens.
  const n = a.length;
  const m = b.length;
  const lcs: Uint32Array[] = Array.from({ length: n + 1 }, () => new Uint32Array(m + 1));
  for (let i = n - 1; i >= 0; i--) for (let j = m - 1; j >= 0; j--) lcs[i]![j] = a[i] === b[j] ? lcs[i + 1]![j + 1]! + 1 : Math.max(lcs[i + 1]![j]!, lcs[i]![j + 1]!);
  const keptWords = (() => {
    let k = 0;
    for (let i = 0, j = 0; i < n && j < m; ) {
      if (a[i] === b[j]) {
        if (/\S/.test(a[i]!)) k++;
        i++;
        j++;
      } else if (lcs[i + 1]![j]! >= lcs[i]![j + 1]!) i++;
      else j++;
    }
    return k;
  })();
  const words = a.filter((t) => /\S/.test(t)).length;
  if (words && keptWords / words < 0.4) return null;
  const out: Match[] = [];
  let pos = 0;
  let cur: Match | null = null;
  let i = 0;
  let j = 0;
  const flush = () => {
    if (cur) out.push(cur);
    cur = null;
  };
  while (i < n || j < m) {
    if (i < n && j < m && a[i] === b[j]) {
      // A space between two changes joins them, so "a b" to "x y" is one change, not two.
      const joinable = cur && /^\s+$/.test(a[i]!) && i + 1 < n && j + 1 < m && a[i + 1] !== b[j + 1];
      if (joinable) {
        cur!.end += a[i]!.length;
        cur!.replacement += b[j]!;
      } else flush();
      pos += a[i]!.length;
      i++;
      j++;
    } else if (j < m && (i >= n || lcs[i]![j + 1]! >= lcs[i + 1]![j]!)) {
      cur ??= { start: pos, end: pos, replacement: "" };
      cur.replacement += b[j]!;
      j++;
    } else {
      cur ??= { start: pos, end: pos, replacement: "" };
      cur.end += a[i]!.length;
      pos += a[i]!.length;
      i++;
    }
  }
  flush();
  return out;
}

/** Splices for the matches (sorted, not overlapping) in one paragraph. */
export function replaceInParagraph(xml: string, para: ParagraphText, matches: readonly Match[], d: Dialect, opts: ReplaceOptions = {}): Splice[] {
  const track = d.kind === "w" ? opts.track : undefined;
  // Text shared by a match and its replacement stays in place with its own formatting (not for placeholders, which change look).
  if (!opts.restyle) matches = matches.map((m) => narrowMatch(para.text, m, !!track)).filter((m): m is Match => m !== null);
  if (!matches.length) return [];
  // Per character: deleted? Per run: insertions at a character offset.
  const deleted = new Uint8Array(para.text.length);
  const inserts = new Map<number, { item: number; offset: number; text: string; first: number }[]>();
  for (const m of matches) {
    for (let i = m.start; i < m.end; i++) deleted[i] = 1;
    if (!m.replacement) continue;
    // A pure insertion goes after the character before it (at the start: before the first one).
    if (m.start === m.end) {
      if (!para.text.length) continue;
      const after = m.start > 0;
      const ch = para.at[after ? m.start - 1 : 0]!;
      const host = para.runs[ch.run]!.standalone ? findHostRun(para, { start: after ? m.start - 1 : 0, end: after ? m.start : 1, replacement: "" }) : ch;
      if (!host) continue;
      const list = inserts.get(host.run) ?? [];
      list.push({ item: host.item, offset: after && host === ch ? host.offset + 1 : host.offset, text: m.replacement, first: host.run });
      inserts.set(host.run, list);
      continue;
    }
    // Untracked: the new text goes where the match starts. Tracked: after the deleted text.
    const ch = track ? para.at[m.end - 1]! : para.at[m.start]!;
    const host = para.runs[ch.run]!.standalone ? findHostRun(para, m) : ch;
    if (!host) continue;
    const list = inserts.get(host.run) ?? [];
    list.push({ item: host.item, offset: track ? host.offset + 1 : host.offset, text: m.replacement, first: para.at[m.start]!.run });
    inserts.set(host.run, list);
  }
  const touched = new Set<number>([...inserts.keys()]);
  for (let i = 0; i < deleted.length; i++) if (deleted[i]) touched.add(para.at[i]!.run);
  const splices: Splice[] = [];
  let charBase = 0;
  const bases: number[] = [];
  for (const r of para.runs) {
    bases.push(charBase);
    charBase += r.items.reduce((n, it) => n + it.text.length, 0);
  }
  for (const ri of [...touched].sort((a, b) => a - b)) {
    const run = para.runs[ri]!;
    if (run.standalone) {
      // A DrawingML break or field: removed when its character is deleted.
      if (deleted[bases[ri]!]) splices.push({ start: run.node.start, end: run.node.end, text: "" });
      continue;
    }
    splices.push({ start: run.node.start, end: run.node.end, text: renderRun(xml, para, ri, bases[ri]!, deleted, inserts.get(ri) ?? [], d, opts, track) });
  }
  return splices;
}

/** For a match that starts on a DrawingML break: the next real run in it. */
function findHostRun(para: ParagraphText, m: Match): { run: number; item: number; offset: number } | undefined {
  for (let i = m.start; i < m.end; i++) {
    const at = para.at[i]!;
    if (!para.runs[at.run]!.standalone) return at;
  }
  for (let ri = para.at[m.start]!.run - 1; ri >= 0; ri--) {
    const r = para.runs[ri]!;
    if (!r.standalone && r.items.length) {
      const item = r.items.length - 1;
      return { run: ri, item, offset: r.items[item]!.text.length };
    }
  }
  return undefined;
}

type Piece = { kind: "keep" | "del"; items: { item: Item; text: string }[] } | { kind: "ins"; text: string; first: number };

function renderRun(xml: string, para: ParagraphText, ri: number, base: number, deleted: Uint8Array, inserts: { item: number; offset: number; text: string; first: number }[], d: Dialect, opts: ReplaceOptions, track: TrackInfo | undefined): string {
  const run = para.runs[ri]!;
  const pieces: Piece[] = [];
  const push = (kind: "keep" | "del", item: Item, text: string) => {
    const last = pieces[pieces.length - 1];
    if (last && last.kind === kind) {
      const prev = last.items[last.items.length - 1];
      if (prev && prev.item === item) prev.text += text;
      else last.items.push({ item, text });
    } else pieces.push({ kind, items: [{ item, text }] });
  };
  let c = base;
  run.items.forEach((item, ii) => {
    for (let o = 0; o <= item.text.length; o++) {
      for (const ins of inserts) if (ins.item === ii && ins.offset === o) pieces.push({ kind: "ins", text: ins.text, first: ins.first });
      if (o === item.text.length) break;
      push(deleted[c] ? "del" : "keep", item, item.text[o]!);
      c++;
    }
  });
  const open = startTag(xml, run.node);
  const name = run.node.name;
  const p = d.kind;
  const rPrXml = run.rPr ? xml.slice(run.rPr.start, run.rPr.end) : "";
  const rPrFor = (first: number) => {
    const src = para.runs[first];
    const base = src && !src.standalone && src.rPr ? xml.slice(src.rPr.start, src.rPr.end) : rPrXml;
    return opts.restyle ? opts.restyle(base, aroundRPr(xml, para, first, deleted)) : base;
  };
  const textEl = (text: string, del: boolean) => {
    const tag = del ? "w:delText" : `${p}:t`;
    const space = d.kind === "w" ? ' xml:space="preserve"' : "";
    return `<${tag}${space}>${escapeText(text)}</${tag}>`;
  };
  const itemsXml = (items: { item: Item; text: string }[], del: boolean) =>
    items
      .map(({ item, text }) => {
        if (item.isText) return textEl(text, del);
        if (item.text === OBJECT) return xml.slice(item.node.start, item.node.end);
        return xml.slice(item.node.start, item.node.end).repeat(text.length);
      })
      .join("");
  const newText = (text: string) => {
    if (d.kind === "w") return text.split(/(\t|\n)/).map((s) => (s === "\t" ? "<w:tab/>" : s === "\n" ? "<w:br/>" : s ? textEl(s, false) : "")).join("");
    return textEl(text.replace(/\n/g, " "), false);
  };
  // Adjacent text elements of one run become one.
  const merge = (body: string) => body.replace(/<\/w:t><w:t xml:space="preserve">/g, "").replace(/<\/w:delText><w:delText xml:space="preserve">/g, "").replace(/<\/a:t><a:t>/g, "");
  const wrap = (rPr: string, body: string) => (body ? `${open}${rPr}${merge(body)}</${name}>` : "");

  if (!track) {
    // One run: kept items and new text in order, the run's own formatting.
    let body = "";
    let restyled = false;
    for (const pc of pieces) {
      if (pc.kind === "keep") body += itemsXml(pc.items, false);
      else if (pc.kind === "ins") {
        body += newText(pc.text);
        restyled = true;
      }
    }
    const rPr = restyled ? rPrFor(ri) : rPrXml;
    // Text that keeps the old look and new text that does not: split the run.
    if (restyled && rPr !== rPrXml && pieces.some((pc) => pc.kind === "keep")) {
      return pieces.map((pc) => (pc.kind === "keep" ? wrap(rPrXml, itemsXml(pc.items, false)) : pc.kind === "ins" ? wrap(rPr, newText(pc.text)) : "")).join("");
    }
    return wrap(rPr, body);
  }
  return pieces
    .map((pc) => {
      if (pc.kind === "keep") return wrap(rPrXml, itemsXml(pc.items, false));
      if (pc.kind === "del") return `<w:del ${attrsW(track)}>${wrap(rPrXml, itemsXml(pc.items, true))}</w:del>`;
      if (pc.kind !== "ins") return "";
      return pc.text ? `<w:ins ${attrsW(track)}>${wrap(rPrFor(pc.first), newText(pc.text))}</w:ins>` : "";
    })
    .join("");
}

/**
 * The formatting of the text next to run `ri`: the nearest run before it (else
 * after it) that has text which stays and is not itself in the placeholder
 * look. Undefined when there is none.
 */
function aroundRPr(xml: string, para: ParagraphText, ri: number, deleted: Uint8Array): string | undefined {
  let base = 0;
  const starts = para.runs.map((r) => {
    const at = base;
    base += r.items.reduce((n, it) => n + it.text.length, 0);
    return at;
  });
  const usable = (i: number) => {
    const r = para.runs[i]!;
    if (r.standalone) return undefined;
    const length = r.items.reduce((n, it) => n + it.text.length, 0);
    let kept = false;
    for (let c = starts[i]!; c < starts[i]! + length && !kept; c++) kept = !deleted[c];
    if (!kept || !r.items.some((it) => it.isText)) return undefined;
    const rPr = r.rPr ? xml.slice(r.rPr.start, r.rPr.end) : "";
    return hasPlaceholderLook(rPr) ? undefined : rPr;
  };
  for (let i = ri - 1; i >= 0; i--) {
    const rPr = usable(i);
    if (rPr !== undefined) return rPr;
  }
  for (let i = ri + 1; i < para.runs.length; i++) {
    const rPr = usable(i);
    if (rPr !== undefined) return rPr;
  }
  return undefined;
}

/** Colours a placeholder is drawn in: the default look, the look on a dark fill, and the older highlight look. */
const PLACEHOLDER_COLORS = "A4161A|FFB4A9|9C0006";
const PLACEHOLDER_COLOR = new RegExp(`(?:w:val|val)="(?:${PLACEHOLDER_COLORS})"`, "i");

/** Run properties in a placeholder look: the placeholder colour, or a highlight. */
export function hasPlaceholderLook(rPr: string): boolean {
  return PLACEHOLDER_COLOR.test(rPr) || /<w:highlight\b|<a:highlight>/.test(rPr);
}

/**
 * Drops a placeholder look from run properties: the highlight, the
 * placeholder colour and the bold that comes with it. With `around` (the
 * formatting of the text next to it), a run in the placeholder colour takes
 * that formatting instead, so a filled value reads like the sentence it is in.
 */
export function unmarkPlaceholder(rPr: string, around?: string): string {
  const coloured = PLACEHOLDER_COLOR.test(rPr);
  if (coloured && around !== undefined) return around;
  let out = rPr
    .replace(/<w:highlight\b[^>]*\/>/g, "")
    .replace(/<a:highlight>[\s\S]*?<\/a:highlight>/g, "")
    .replace(new RegExp(`<w:color w:val="(?:${PLACEHOLDER_COLORS})"\\/>`, "gi"), "")
    .replace(new RegExp(`<a:solidFill><a:srgbClr val="(?:${PLACEHOLDER_COLORS})"\\/><\\/a:solidFill>`, "gi"), "");
  if (coloured) out = out.replace(/<w:b\/>|<w:bCs\/>/g, "").replace(/(<a:rPr\b[^>]*?)\s+b="1"/, "$1");
  // An rPr left empty is dropped.
  return out.replace(/^<w:rPr><\/w:rPr>$/, "").replace(/^<a:rPr><\/a:rPr>$/, "<a:rPr/>");
}

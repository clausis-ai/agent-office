import {
  type ChangeKind,
  type DocumentBlock,
  type DocumentSpec,
  type DocumentSpecInput,
  type Inline,
  inlineText,
  type ListItem,
  listItemParts,
  parseDocumentSpec,
  type Run,
} from "@vatsonai/office-spec";
import { buildDocument, type BuildDocumentOptions } from "./build";
import { changeDate } from "./inline";

// Redlines: what changed between two versions of a document, as tracked
// changes Word shows and can accept or reject. `redlineSpec` compares two
// DocumentSpecs block by block (headings, paragraphs, list items, definitions,
// table rows) and word by word inside a changed paragraph, keeping bold and
// italic; `markChanges` compiles the result. `diffWords` and `redlineRunsXml`
// are the same word diff for code that edits an existing file's XML.

export interface RedlineOptions {
  /** Author of every change. */
  author: string;
  /** ISO 8601 date of every change; none when omitted. */
  date?: string;
  /** Keep Track Changes on in Word, so later edits are tracked too. */
  record?: boolean;
}

export interface RedlineStats {
  /** Blocks, list items, definitions or table rows added. */
  inserted: number;
  /** Blocks, list items, definitions or table rows removed. */
  deleted: number;
  /** Paragraphs and items changed inside, word by word. */
  modified: number;
  unchanged: number;
  /** The title changed: the redline carries the new one (a title holds no change marks). */
  titleChanged: boolean;
}

export interface RedlineSpecResult {
  spec: DocumentSpec;
  stats: RedlineStats;
}

export type MarkChangesResult =
  | ({ ok: true; bytes: Uint8Array; feedback: string } & RedlineSpecResult)
  | { ok: false; stage: "old" | "new" | "spec"; feedback: string };

// ---------------------------------------------------------------- word diff

export type DiffOp = "equal" | "insert" | "delete";

export interface DiffPart {
  op: DiffOp;
  text: string;
}

/**
 * Words, `[[placeholders]]` and single other characters, each with the spaces
 * after it (as Word's compare marks "30 " rather than "30"), and leading spaces.
 * A word keeps inner points, commas, colons and slashes: 9:00, 2,000.50 and
 * 1.1 change whole.
 */
const TOKEN = /^\s+|\[\[[^\]]*\]\]\s*|[\p{L}\p{N}](?:[\p{L}\p{N}_'’-]|[.,:/](?=[\p{L}\p{N}]))*\s*|[^\s]\s*/gu;

export function tokenize(text: string): string[] {
  return text.match(TOKEN) ?? [];
}

/**
 * Longest common subsequence of two token lists, as index pairs. The common
 * head and tail are trimmed first (most edits touch a small middle), by
 * `same`, which may be stricter than `eq`: a tail that only looks alike must
 * not pull the match to the end.
 */
function lcsPairs<T>(a: readonly T[], b: readonly T[], eq: (x: T, y: T) => boolean, same = eq): [number, number][] {
  let head = 0;
  while (head < a.length && head < b.length && same(a[head]!, b[head]!)) head++;
  let tail = 0;
  while (tail < a.length - head && tail < b.length - head && same(a[a.length - 1 - tail]!, b[b.length - 1 - tail]!)) tail++;
  const n = a.length - head - tail;
  const m = b.length - head - tail;
  const pairs: [number, number][] = [];
  for (let i = 0; i < head; i++) pairs.push([i, i]);
  if (n > 0 && m > 0) {
    const w = m + 1;
    const table = new Uint32Array((n + 1) * w);
    for (let i = n - 1; i >= 0; i--) {
      for (let j = m - 1; j >= 0; j--) {
        table[i * w + j] = eq(a[head + i]!, b[head + j]!) ? table[(i + 1) * w + j + 1]! + 1 : Math.max(table[(i + 1) * w + j]!, table[i * w + j + 1]!);
      }
    }
    let i = 0;
    let j = 0;
    while (i < n && j < m) {
      if (eq(a[head + i]!, b[head + j]!)) {
        pairs.push([head + i, head + j]);
        i++;
        j++;
      } else if (table[(i + 1) * w + j]! >= table[i * w + j + 1]!) i++;
      else j++;
    }
  }
  for (let k = tail; k > 0; k--) pairs.push([a.length - k, b.length - k]);
  return pairs;
}

/** Edit script over two token lists: equal, delete and insert steps in order (deletions before insertions in a gap). */
function script<T>(a: readonly T[], b: readonly T[], eq: (x: T, y: T) => boolean, same = eq): { op: DiffOp; a?: number; b?: number }[] {
  const out: { op: DiffOp; a?: number; b?: number }[] = [];
  let i = 0;
  let j = 0;
  for (const [pi, pj] of [...lcsPairs(a, b, eq, same), [a.length, b.length] as [number, number]]) {
    while (i < pi) out.push({ op: "delete", a: i++ });
    while (j < pj) out.push({ op: "insert", b: j++ });
    if (pi < a.length && pj < b.length) out.push({ op: "equal", a: i++, b: j++ });
  }
  return out;
}

type Edit<T> = { op: "equal"; a: T; b: T } | { op: "delete"; a: T } | { op: "insert"; b: T };

/** Edits of two lists, as items rather than indices. */
function edits<T>(a: readonly T[], b: readonly T[], eq: (x: T, y: T) => boolean, same = eq): Edit<T>[] {
  return script(a, b, eq, same).map((s): Edit<T> => (s.op === "equal" ? { op: "equal", a: a[s.a!]!, b: b[s.b!]! } : s.op === "delete" ? { op: "delete", a: a[s.a!]! } : { op: "insert", b: b[s.b!]! }));
}

/**
 * Readable edits: a whitespace-only equal step between two changes joins them
 * (it becomes a deletion and an insertion), and in each changed stretch the
 * deletions come before the insertions, so the old words read first.
 */
function tidy<T>(steps: Edit<T>[], space: (x: T) => boolean): Edit<T>[] {
  const joined: Edit<T>[] = [];
  steps.forEach((e, k) => {
    const prev = joined[joined.length - 1];
    const next = steps[k + 1];
    if (e.op === "equal" && space(e.a) && prev && prev.op !== "equal" && next && next.op !== "equal") {
      joined.push({ op: "delete", a: e.a }, { op: "insert", b: e.b });
    } else joined.push(e);
  });
  const out: Edit<T>[] = [];
  let stretch: Edit<T>[] = [];
  const flush = () => {
    out.push(...stretch.filter((e) => e.op === "delete"), ...stretch.filter((e) => e.op === "insert"));
    stretch = [];
  };
  for (const e of joined) {
    if (e.op === "equal") {
      flush();
      out.push(e);
    } else stretch.push(e);
  }
  flush();
  return out;
}

/**
 * Word-level diff of two texts. A space alone between two changes joins them,
 * so "net 30 days" to "net 45 business days" reads as one deletion and one
 * insertion rather than a patchwork.
 */
export function diffWords(oldText: string, newText: string): DiffPart[] {
  const steps = tidy(edits(tokenize(oldText), tokenize(newText), (x, y) => x === y), (t) => /^\s+$/.test(t));
  const out: DiffPart[] = [];
  for (const e of steps) {
    const text = e.op === "insert" ? e.b : e.a;
    const last = out[out.length - 1];
    if (last && last.op === e.op) last.text += text;
    else out.push({ op: e.op, text });
  }
  return out;
}

// ------------------------------------------------------------ inline diff

interface Token {
  text: string;
  bold?: boolean;
  italic?: boolean;
  placeholder?: boolean;
  /** Notes and comment of the run this token ends, kept from the new version. */
  tail?: Pick<Exclude<Run, string>, "footnote" | "endnote" | "comment">;
}

function inlineTokens(inline: Inline): Token[] {
  const runs: Run[] = typeof inline === "string" ? [inline] : inline;
  return runs.flatMap((r) => {
    const style = typeof r === "string" ? {} : { bold: r.bold || undefined, italic: r.italic || undefined, placeholder: r.placeholder || undefined };
    // Deleted text of a run already marked is not part of this version.
    if (typeof r !== "string" && r.del) return [];
    const words = tokenize(typeof r === "string" ? r : r.text).map((text) => ({ text, ...style }) as Token);
    if (typeof r !== "string" && words.length && (r.footnote || r.endnote || r.comment)) {
      words[words.length - 1]!.tail = { footnote: r.footnote, endnote: r.endnote, comment: r.comment };
    }
    return words;
  });
}

const sameStyle = (x: Token, y: Token) => Boolean(x.bold) === Boolean(y.bold) && Boolean(x.italic) === Boolean(y.italic) && Boolean(x.placeholder) === Boolean(y.placeholder);

/** A run object from a token and its mark. */
function tokenRun(t: Token, mark: { ins?: true; del?: true; was?: { bold?: boolean; italic?: boolean } }): Exclude<Run, string> {
  return {
    text: t.text,
    ...(t.bold ? { bold: true } : {}),
    ...(t.italic ? { italic: true } : {}),
    ...(t.placeholder ? { placeholder: true } : {}),
    ...mark,
    ...(mark.del ? {} : (t.tail ?? {})),
  };
}

const runKey = (r: Exclude<Run, string>) => JSON.stringify({ ...r, text: "" });

/** Joins neighbouring runs with the same marks; a run with a note or comment ends its group. */
function mergeRuns(runs: Exclude<Run, string>[]): Exclude<Run, string>[] {
  const out: Exclude<Run, string>[] = [];
  for (const r of runs) {
    const last = out[out.length - 1];
    const plain = (x: Exclude<Run, string>) => !x.footnote && !x.endnote && !x.comment;
    if (last && plain(last) && runKey(last) === runKey({ ...r, footnote: undefined, endnote: undefined, comment: undefined }) && !r.placeholder) {
      last.text += r.text;
      if (r.footnote) last.footnote = r.footnote;
      if (r.endnote) last.endnote = r.endnote;
      if (r.comment) last.comment = r.comment;
    } else out.push({ ...r });
  }
  // `undefined` keys from the spread would fail strict parsing: drop them.
  return out.map((r) => Object.fromEntries(Object.entries(r).filter(([, v]) => v !== undefined)) as Exclude<Run, string>);
}

/**
 * Runs of `newer` with what changed from `older` marked: deleted words as
 * `del` runs, added words as `ins` runs, words whose bold or italic changed
 * with `was`. Equal when nothing changed (then `changed` is false).
 */
export function diffInline(older: Inline, newer: Inline): { runs: Exclude<Run, string>[]; changed: boolean } {
  const steps = tidy(edits(inlineTokens(older), inlineTokens(newer), (x, y) => x.text === y.text, (x, y) => x.text === y.text && sameStyle(x, y)), (t) => /^\s+$/.test(t.text));
  let changed = false;
  const runs = steps.map((e) => {
    if (e.op === "equal") {
      if (sameStyle(e.a, e.b)) return tokenRun(e.b, {});
      changed = true;
      return tokenRun(e.b, { was: { bold: Boolean(e.a.bold), italic: Boolean(e.a.italic) } });
    }
    changed = true;
    return e.op === "delete" ? tokenRun(e.a, { del: true }) : tokenRun(e.b, { ins: true });
  });
  return { runs: mergeRuns(runs), changed };
}

// ----------------------------------------------------------- block diff

type Unit =
  | { type: "block"; block: DocumentBlock }
  | { type: "item"; style: "bullet" | "number" | "clauses"; item: ListItem; restart?: boolean }
  | { type: "definition"; item: { term: string; text: Inline } };

function units(blocks: readonly DocumentBlock[]): Unit[] {
  return blocks.flatMap((b): Unit[] => {
    if (b.kind === "list") return b.items.map((item, k) => ({ type: "item", style: b.style, item, restart: k === 0 ? b.restart : undefined }));
    if (b.kind === "definitions") return b.items.map((item) => ({ type: "definition", item }));
    return [{ type: "block", block: b }];
  });
}

/** The text a unit compares by, and the kind that may pair with it. */
function unitText(u: Unit): { kind: string; text: string } {
  if (u.type === "item") {
    const { text, level } = listItemParts(u.item);
    return { kind: `item:${u.style}:${level}`, text: inlineText(text) };
  }
  if (u.type === "definition") return { kind: `def:${u.item.term.toLowerCase()}`, text: `${u.item.term}\u0000${inlineText(u.item.text)}` };
  const b = u.block;
  if (b.kind === "heading") return { kind: `heading:${b.level}`, text: b.text };
  if (b.kind === "paragraph") return { kind: "paragraph", text: inlineText(b.text) };
  if (b.kind === "table") return { kind: `table:${b.columns.length}`, text: JSON.stringify([b.columns, b.rows]) };
  return { kind: b.kind, text: JSON.stringify(b) };
}

/** Exact sameness, formatting included. */
function unitKey(u: Unit): string {
  return JSON.stringify(u.type === "item" ? [u.style, u.item] : u.type === "definition" ? u.item : u.block);
}

/** How alike two texts are: shared words over all words (Dice), 0 to 1. */
function likeness(x: string, y: string): number {
  const words = (s: string) => s.toLowerCase().match(/[\p{L}\p{N}]+/gu) ?? [];
  const a = words(x);
  const b = words(y);
  if (!a.length && !b.length) return 1;
  const counts = new Map<string, number>();
  for (const w of a) counts.set(w, (counts.get(w) ?? 0) + 1);
  let shared = 0;
  for (const w of b) {
    const c = counts.get(w) ?? 0;
    if (c > 0) {
      shared++;
      counts.set(w, c - 1);
    }
  }
  return (2 * shared) / (a.length + b.length);
}

/** Two units this alike are one unit edited, not one removed and another added. */
const PAIR_LIKENESS = 0.4;

type Step = { op: "equal"; old: Unit; new: Unit } | { op: "modify"; old: Unit; new: Unit } | { op: "delete"; old: Unit } | { op: "insert"; new: Unit };

function alignUnits(a: Unit[], b: Unit[]): Step[] {
  const ka = a.map(unitKey);
  const kb = b.map(unitKey);
  const steps: Step[] = [];
  let i = 0;
  let j = 0;
  const gap = (ei: number, ej: number) => {
    // Pair same-kind units in order within the gap when they are alike enough.
    const olds = a.slice(i, ei);
    const news = b.slice(j, ej);
    let q = 0;
    for (const o of olds) {
      const ot = unitText(o);
      const hit = news.findIndex((n, idx) => idx >= q && unitText(n).kind === ot.kind && likeness(ot.text, unitText(n).text) >= PAIR_LIKENESS);
      if (hit < 0) {
        steps.push({ op: "delete", old: o });
        continue;
      }
      for (; q < hit; q++) steps.push({ op: "insert", new: news[q]! });
      steps.push({ op: "modify", old: o, new: news[hit]! });
      q = hit + 1;
    }
    for (; q < news.length; q++) steps.push({ op: "insert", new: news[q]! });
    i = ei;
    j = ej;
  };
  for (const [pi, pj] of lcsPairs(ka, kb, (x, y) => x === y)) {
    gap(pi, pj);
    steps.push({ op: "equal", old: a[pi]!, new: b[pj]! });
    i = pi + 1;
    j = pj + 1;
  }
  gap(a.length, b.length);
  return steps;
}

interface Counter {
  stats: RedlineStats;
}

function markedInline(text: Inline, kind: ChangeKind): Exclude<Run, string>[] {
  return inlineTokens(text).map((t) => tokenRun(t, kind === "insert" ? { ins: true } : { del: true }));
}

/** A list item or definition text, whole, as inserted or deleted runs. */
function markedItem(item: ListItem, kind: ChangeKind): ListItem {
  const { text, level } = listItemParts(item);
  return { text: mergeRuns(markedInline(text, kind)), level, change: kind };
}

/** The output of one step: blocks, or items to join into the list or definitions around them. */
type Piece =
  | { type: "block"; block: DocumentBlock }
  | { type: "item"; style: "bullet" | "number" | "clauses"; item: ListItem; restart?: boolean }
  | { type: "definition"; item: { term: string; text: Inline } };

function stepPieces(step: Step, c: Counter): Piece[] {
  const s = c.stats;
  if (step.op === "equal") {
    s.unchanged++;
    return [step.new];
  }
  if (step.op === "delete" || step.op === "insert") {
    const kind: ChangeKind = step.op;
    const u = step.op === "delete" ? step.old : step.new;
    s[kind === "insert" ? "inserted" : "deleted"]++;
    if (u.type === "item") return [{ ...u, item: markedItem(u.item, kind) }];
    if (u.type === "definition") return [{ type: "definition", item: { term: u.item.term, text: mergeRuns(markedInline(u.item.text, kind)) } }];
    return [{ type: "block", block: markedBlock(u.block, kind) }];
  }
  // modify
  const o = step.old;
  const n = step.new;
  if (o.type === "item" && n.type === "item") {
    const { runs, changed } = diffInline(listItemParts(o.item).text, listItemParts(n.item).text);
    s[changed ? "modified" : "unchanged"]++;
    const own = typeof n.item === "object" && !Array.isArray(n.item) ? n.item : undefined;
    return [{ ...n, item: { text: runs, level: listItemParts(n.item).level, ...(own?.comment ? { comment: own.comment } : {}) } }];
  }
  if (o.type === "definition" && n.type === "definition") {
    const { runs, changed } = diffInline(o.item.text, n.item.text);
    s[changed ? "modified" : "unchanged"]++;
    return [{ type: "definition", item: { term: n.item.term, text: runs } }];
  }
  if (o.type === "block" && n.type === "block") {
    const ob = o.block;
    const nb = n.block;
    if (ob.kind === "paragraph" && nb.kind === "paragraph") {
      const { runs, changed } = diffInline(ob.text, nb.text);
      s[changed ? "modified" : "unchanged"]++;
      return [{ type: "block", block: { ...nb, text: runs } }];
    }
    if (ob.kind === "table" && nb.kind === "table" && ob.columns.length === nb.columns.length) {
      return [{ type: "block", block: tableRedline(ob, nb, c) }];
    }
    // A heading holds plain text: the old one goes, the new one comes.
    s.deleted++;
    s.inserted++;
    return [
      { type: "block", block: markedBlock(ob, "delete") },
      { type: "block", block: markedBlock(nb, "insert") },
    ];
  }
  s.deleted++;
  s.inserted++;
  return [...stepPieces({ op: "delete", old: o }, { stats: { ...s } }), ...stepPieces({ op: "insert", new: n }, { stats: { ...s } })];
}

function markedBlock(b: DocumentBlock, kind: ChangeKind): DocumentBlock {
  switch (b.kind) {
    case "heading":
      return { ...b, change: kind };
    case "paragraph":
      return { ...b, text: mergeRuns(markedInline(b.text, kind)), change: kind };
    case "table":
      return { ...b, rowChanges: b.rows.map(() => kind) };
    default:
      // Images, contents, breaks: no change mark of their own; they stay as the new version has them.
      return b;
  }
}

/** Rows of two tables with the same columns: kept, deleted or inserted (a changed row is both). */
function tableRedline(ob: Extract<DocumentBlock, { kind: "table" }>, nb: Extract<DocumentBlock, { kind: "table" }>, c: Counter): Extract<DocumentBlock, { kind: "table" }> {
  const key = (r: unknown[]) => JSON.stringify(r);
  const rows: (typeof nb.rows)[number][] = [];
  const marks: (ChangeKind | null)[] = [];
  for (const step of script(ob.rows.map(key), nb.rows.map(key), (x, y) => x === y)) {
    if (step.op === "equal") {
      rows.push(nb.rows[step.b!]!);
      marks.push(null);
      c.stats.unchanged++;
    } else if (step.op === "delete") {
      rows.push(ob.rows[step.a!]!);
      marks.push("delete");
      c.stats.deleted++;
    } else {
      rows.push(nb.rows[step.b!]!);
      marks.push("insert");
      c.stats.inserted++;
    }
  }
  const { rowChanges: _ignored, ...rest } = nb;
  return marks.some(Boolean) ? { ...rest, rows, rowChanges: marks } : { ...rest, rows };
}

/** Pieces back into blocks: neighbouring items of one list style form one list, definitions one definitions block. */
function joinPieces(pieces: Piece[]): DocumentBlock[] {
  const out: DocumentBlock[] = [];
  for (const p of pieces) {
    const last = out[out.length - 1];
    if (p.type === "item") {
      if (last?.kind === "list" && last.style === p.style && !p.restart) last.items.push(p.item);
      else out.push({ kind: "list", style: p.style, items: [p.item], ...(p.restart ? { restart: true } : {}) });
    } else if (p.type === "definition") {
      if (last?.kind === "definitions") last.items.push(p.item);
      else out.push({ kind: "definitions", items: [p.item] });
    } else out.push(p.block);
  }
  return out;
}

/**
 * The redline of two versions as a DocumentSpec: the new version, with what
 * the old one had and the new one lacks as tracked deletions, and what is new
 * as tracked insertions. Page setup, header, footer and comments come from
 * the new version.
 */
export function redlineSpec(older: DocumentSpec, newer: DocumentSpec, opts: RedlineOptions): RedlineSpecResult {
  const stats: RedlineStats = { inserted: 0, deleted: 0, modified: 0, unchanged: 0, titleChanged: older.title.trim() !== newer.title.trim() };
  const steps = alignUnits(units(older.blocks), units(newer.blocks));
  const blocks = joinPieces(steps.flatMap((s) => stepPieces(s, { stats })));
  const spec: DocumentSpec = {
    ...newer,
    trackChanges: { author: opts.author, ...(opts.date ? { date: opts.date } : {}), ...(opts.record ? { record: true } : {}) },
    blocks,
  };
  return { spec, stats };
}

/** A redline .docx of two DocumentSpec versions: word-level tracked changes Word can accept or reject. */
export async function markChanges(older: DocumentSpecInput | DocumentSpec, newer: DocumentSpecInput | DocumentSpec, opts: RedlineOptions & BuildDocumentOptions): Promise<MarkChangesResult> {
  const a = parseDocumentSpec(older);
  if (!a.ok) return { ok: false, stage: "old", feedback: a.issues.map((i) => `${i.path}: ${i.message}`).join("\n") };
  const b = parseDocumentSpec(newer);
  if (!b.ok) return { ok: false, stage: "new", feedback: b.issues.map((i) => `${i.path}: ${i.message}`).join("\n") };
  const { spec, stats } = redlineSpec(a.spec, b.spec, opts);
  const built = await buildDocument(spec, opts);
  if (!built.ok) return { ok: false, stage: "spec", feedback: built.feedback };
  return { ok: true, bytes: built.bytes, spec: built.spec, stats, feedback: built.feedback };
}

// ------------------------------------------------------------- raw XML

const escapeXml = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

export interface RedlineXmlOptions {
  author: string;
  /** ISO 8601; left out when omitted. */
  date?: string;
  /** The run properties to keep on every run, as `<w:rPr>...</w:rPr>` XML. */
  rPr?: string;
  /** First w:id for the w:ins and w:del elements; pick one no annotation in the file uses. Default 1. */
  firstId?: number;
}

/**
 * WordprocessingML runs that turn `oldText` into `newText` as tracked changes:
 * `<w:r>` for kept words, `<w:del>` for removed, `<w:ins>` for added, each with
 * `rPr`. For editing an existing paragraph in place: replace its runs with
 * `xml`; `nextId` is the next free change id.
 */
export function redlineRunsXml(oldText: string, newText: string, opts: RedlineXmlOptions): { xml: string; nextId: number; parts: DiffPart[] } {
  let id = opts.firstId ?? 1;
  const rPr = opts.rPr ?? "";
  const attrs = () => ` w:id="${id++}" w:author="${escapeXml(opts.author)}"${opts.date ? ` w:date="${escapeXml(changeDate(opts.date))}"` : ""}`;
  const parts = diffWords(oldText, newText);
  const xml = parts
    .map((p) => {
      const text = escapeXml(p.text);
      if (p.op === "equal") return `<w:r>${rPr}<w:t xml:space="preserve">${text}</w:t></w:r>`;
      if (p.op === "delete") return `<w:del${attrs()}><w:r>${rPr}<w:delText xml:space="preserve">${text}</w:delText></w:r></w:del>`;
      return `<w:ins${attrs()}><w:r>${rPr}<w:t xml:space="preserve">${text}</w:t></w:r></w:ins>`;
    })
    .join("");
  return { xml, nextId: id, parts };
}

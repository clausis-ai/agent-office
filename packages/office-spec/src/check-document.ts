import type { SpecIssue } from "./common";
import { type DocumentSpec, type Inline, inlineText, listItemParts } from "./document";
import { PLACEHOLDER_PATTERN } from "./placeholder";
import { unitPriceTotal } from "./totals";

// Semantic checks for Word documents. Errors: data that cannot compile (ragged
// tables). Warnings cite the document rules: P1 real structure (heading levels,
// typed numbering), P2 clean pages (empty pages, lone headings, wide tables),
// P3 finished text (placeholders). Each issue carries its rule id.

export const DOCUMENT_LIMITS = {
  /** Columns that still fit a portrait page at body size; beyond this, use landscape. */
  portraitTableColumns: 7,
  landscapeTableColumns: 12,
} as const;

/** Numbering typed by hand at the start of a paragraph: "1.", "2)", "a)", "iv.", "•", "-". */
const TYPED_NUMBERING = /^\s*(?:\d{1,3}[.)]|[a-z][.)]|[ivx]{1,5}[.)]|[IVX]{1,5}[.)]|[•▪◦*-])\s+\S/;

const PLACEHOLDERS: readonly RegExp[] = [
  /\blorem ipsum\b/i,
  /\bTBD\b/,
  /\bTODO\b/,
  /\bX{3,}\b/,
  /\[(?:insert|name|date|company|amount|address|placeholder|your)[^\]]*\]/i,
  /\bplaceholder\b/i,
];

export function checkDocumentSpec(spec: DocumentSpec): SpecIssue[] {
  const issues: SpecIssue[] = [];
  const err = (rule: string, path: string, message: string) => issues.push({ path, severity: "error", message, rule });
  const warn = (rule: string, path: string, message: string) => issues.push({ path, severity: "warning", message, rule });

  const placeholder = (path: string, raw: string) => {
    // A marked placeholder ([[...]]) is meant: the tools count those instead.
    const text = raw.replace(PLACEHOLDER_PATTERN, "");
    const hit = PLACEHOLDERS.map((re) => re.exec(text)?.[0]).find(Boolean);
    if (hit) warn("P3", path, `Placeholder text "${hit}"; write the real content or drop it`);
  };
  placeholder("title", spec.title);
  if (spec.subtitle) placeholder("subtitle", spec.subtitle);

  // Orientation of the section each block is in: a `section` block may turn the page.
  let landscape = spec.page.orientation === "landscape";
  let lastHeading = 0;
  let tocs = 0;
  const blocks = spec.blocks;

  blocks.forEach((block, i) => {
    const bp = `blocks[${i}]`;
    switch (block.kind) {
      case "heading": {
        if (block.level > lastHeading + 1) {
          warn("P1", `${bp}.level`, `Heading level ${block.level} follows level ${lastHeading || "none"}; do not skip levels`);
        }
        lastHeading = block.level;
        const next = blocks[i + 1];
        if (!next || next.kind === "pageBreak" || next.kind === "section") {
          warn("P2", bp, "Heading has no content after it on the same page");
        }
        placeholder(`${bp}.text`, block.text);
        break;
      }
      case "paragraph": {
        const text = inlineText(block.text);
        if (TYPED_NUMBERING.test(text)) {
          warn("P1", `${bp}.text`, "Paragraph starts with typed numbering or a bullet; use a list block instead");
        }
        placeholder(`${bp}.text`, text);
        break;
      }
      case "list": {
        let prev = -1;
        if (block.restart && block.style !== "clauses") warn("P1", `${bp}.restart`, 'restart applies to "clauses" lists; other numbered lists start at 1');
        block.items.forEach((item, k) => {
          const { text, level } = listItemParts(item);
          const t = inlineText(text);
          const ip = `${bp}.items[${k}]`;
          if (level > prev + 1) warn("P1", ip, "Nested item has no parent item before it");
          if (level > 1 && block.style !== "clauses") err("P1", `${ip}.level`, 'Level 2 needs style "clauses"; bullet and number lists nest once');
          prev = level;
          if (TYPED_NUMBERING.test(t)) warn("P1", ip, "List item starts with typed numbering; the list numbers itself");
          placeholder(ip, t);
        });
        break;
      }
      case "table": {
        const n = block.columns.length;
        block.rows.forEach((row, r) => {
          if (row.length !== n) err("P2", `${bp}.rows[${r}]`, `Row has ${row.length} cells; the table has ${n} columns`);
          row.forEach((cell, c) => {
            if (typeof cell === "string") placeholder(`${bp}.rows[${r}][${c}]`, cell);
          });
        });
        if (block.rowChanges && block.rowChanges.length !== block.rows.length) {
          err("P2", `${bp}.rowChanges`, `rowChanges has ${block.rowChanges.length} entries; the table has ${block.rows.length} rows`);
        }
        if (block.align && block.align.length !== n) {
          err("P2", `${bp}.align`, `align has ${block.align.length} entries; the table has ${n} columns`);
        }
        const unitTotal = unitPriceTotal(block.columns, block.rows);
        if (unitTotal) warn("P3", `${bp}.rows[${block.rows.length - 1}]`, unitTotal);
        const max = landscape ? DOCUMENT_LIMITS.landscapeTableColumns : DOCUMENT_LIMITS.portraitTableColumns;
        if (n > max) {
          warn("P2", `${bp}.columns`, `${n} columns do not fit the page width${landscape ? "" : "; use landscape pages or split the table"}`);
        }
        break;
      }
      case "pageBreak": {
        const prev = blocks[i - 1];
        if (i === blocks.length - 1 || prev?.kind === "pageBreak" || prev?.kind === "section") {
          warn("P2", bp, "Page break makes an empty page");
        }
        break;
      }
      case "section": {
        if (block.orientation) landscape = block.orientation === "landscape";
        const prev = blocks[i - 1];
        if (i === blocks.length - 1 || prev?.kind === "pageBreak" || prev?.kind === "section") {
          warn("P2", bp, "Section break makes an empty page");
        }
        break;
      }
      case "toc": {
        tocs++;
        if (tocs > 1) warn("P1", bp, "A second table of contents; keep one");
        if (!blocks.some((b) => b.kind === "heading" && b.level <= block.levels)) warn("P1", bp, "Table of contents with no headings to list");
        break;
      }
      case "image": {
        const svg = /^data:image\/svg\+xml/.test(block.src);
        if (block.fallback && !svg) warn("P2", `${bp}.fallback`, "fallback is for SVG images only");
        if (block.fallback && !/^data:image\/(png|jpeg);base64,/.test(block.fallback)) err("P2", `${bp}.fallback`, "fallback must be a PNG or JPEG data: URI");
        if (block.caption) placeholder(`${bp}.caption`, block.caption);
        break;
      }
      case "definitions": {
        const seen = new Set<string>();
        block.items.forEach((item, k) => {
          const key = item.term.trim().toLowerCase();
          if (seen.has(key)) warn("P1", `${bp}.items[${k}].term`, `"${item.term}" is defined twice`);
          seen.add(key);
          placeholder(`${bp}.items[${k}].text`, inlineText(item.text));
        });
        break;
      }
    }
  });

  checkReview(spec, err, warn);
  return issues;
}

type Report = (rule: string, path: string, message: string) => void;

/** Comments, bookmarks and tracked changes: every reference resolves, every comment is anchored, every change has an author. */
function checkReview(spec: DocumentSpec, err: Report, warn: Report): void {
  const commentIds = new Set<string>();
  (spec.comments ?? []).forEach((c, k) => {
    if (commentIds.has(c.id)) err("P1", `comments[${k}].id`, `Comment id "${c.id}" is used twice`);
    commentIds.add(c.id);
  });
  const anchored = new Set<string>();
  const bookmarks = new Set<string>();
  let changes = 0;
  let authorless = "";
  const anchor = (path: string, id: string | undefined) => {
    if (!id) return;
    if (!commentIds.has(id)) {
      const known = [...commentIds];
      err("P1", path, `No comment with id "${id}" in comments (${known.length ? `defined: ${known.map((k) => `"${k}"`).join(", ")}` : "none defined"}). Add { "id": "${id}", "author": "...", "text": "..." } to the top-level comments, or drop the comment field`);
    }
    anchored.add(id);
  };
  const mark = (path: string, author?: string) => {
    changes++;
    if (!author && !spec.trackChanges?.author && !authorless) authorless = path;
  };
  const inline = (path: string, text: Inline) => {
    if (typeof text === "string") return;
    text.forEach((r, k) => {
      if (typeof r === "string") return;
      const rp = `${path}[${k}]`;
      anchor(`${rp}.comment`, r.comment);
      if (r.ins && r.del) err("P1", rp, "A run is an insertion or a deletion, not both");
      if (r.ins || r.del || r.was) mark(rp, r.author);
      if ((r.footnote || r.endnote) && r.del) warn("P1", rp, "A note on deleted text is deleted with it; put it on kept text");
    });
  };
  spec.blocks.forEach((b, i) => {
    const bp = `blocks[${i}]`;
    if ("bookmark" in b && b.bookmark) {
      if (bookmarks.has(b.bookmark)) err("P1", `${bp}.bookmark`, `Bookmark "${b.bookmark}" is used twice`);
      bookmarks.add(b.bookmark);
    }
    if ("comment" in b) anchor(`${bp}.comment`, b.comment);
    if ("change" in b && b.change) mark(bp);
    if (b.kind === "paragraph") inline(`${bp}.text`, b.text);
    if (b.kind === "definitions") b.items.forEach((d, k) => inline(`${bp}.items[${k}].text`, d.text));
    if (b.kind === "list") {
      b.items.forEach((item, k) => {
        const ip = `${bp}.items[${k}]`;
        if (typeof item === "object" && !Array.isArray(item)) {
          anchor(`${ip}.comment`, item.comment);
          if (item.change) mark(ip);
        }
        inline(ip, listItemParts(item).text);
      });
    }
    if (b.kind === "table" && b.rowChanges?.some(Boolean)) mark(`${bp}.rowChanges`);
  });
  (spec.comments ?? []).forEach((c, k) => {
    if (!anchored.has(c.id)) err("P1", `comments[${k}]`, `Comment "${c.id}" is not anchored: set comment: "${c.id}" on a run or block`);
  });
  if (changes > 0 && authorless) err("P1", authorless, "Tracked changes need an author: set trackChanges.author");
}

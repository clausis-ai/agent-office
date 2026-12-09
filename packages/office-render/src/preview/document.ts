import JSZip from "jszip";
import { wrappedLines, textWidth, BOLD_WIDTH } from "../text-measure";
import { decodeXml } from "../xml";
import { fontFindings, placeholderFindings, type PreviewDraft } from "./common";
import type { PreviewFinding } from "./types";
import { documentDesignFindings } from "./design";

// Level 1 for documents: paragraphs and tables read back from the .docx and
// set on pages with the engine's text measurement. The page breaks are an
// estimate (Word's own line breaking and widow rules differ a little), and
// every result says so; level 2 counts the real pages.

const TWIP = 20;
const attr = (tag: string, name: string) => new RegExp(`\\b${name}="([^"]*)"`).exec(tag)?.[1];

interface ParaStyle {
  sizePt: number;
  bold: boolean;
  beforePt: number;
  afterPt: number;
  /** Line height factor from `w:spacing w:line` (auto rule; 240 = single). */
  line: number;
  keepNext: boolean;
  heading?: number;
  font?: string;
}

export interface DocParagraph {
  type: "p";
  text: string;
  style: string;
  heading?: number;
  title: boolean;
  list: boolean;
  level: number;
  sizePt: number;
  bold: boolean;
  beforePt: number;
  afterPt: number;
  line: number;
  keepNext: boolean;
  pageBreakBefore: boolean;
  /** A `w:br w:type="page"` after the text. */
  breakAfter: boolean;
  indentPt: number;
  /** Inline pictures: their height in points. */
  pictures: number[];
  /** A numbered (not bulleted) list item. */
  numbered?: boolean;
  /** The font of its first run, else of its style. */
  font?: string;
}

export interface DocTable {
  type: "table";
  cols: number[];
  rows: DocParagraph[][][];
  /** Cell shading per row and cell. */
  fills?: (string | undefined)[][];
}

export interface PageGeometry {
  pageW: number;
  pageH: number;
  margins: { top: number; bottom: number; left: number; right: number };
}

export interface DocSection extends PageGeometry {
  /** Starts on the same page as the section before (a continuous section break). */
  continuous: boolean;
}

export interface DocModel extends PageGeometry {
  blocks: (DocParagraph | DocTable)[];
  /** The document's sections in order, each with its own page size and margins; the top-level page fields are the last one's. */
  sections?: DocSection[];
  /** Per block, the index of its section in `sections`. */
  blockSections?: number[];
  fonts: Set<string>;
  embedded: Set<string>;
}

function stylesOf(xml: string, fonts: Set<string>): { base: ParaStyle; styles: Map<string, Partial<ParaStyle> & { basedOn?: string }> } {
  const own = (body: string): Partial<ParaStyle> => {
    const out: Partial<ParaStyle> = {};
    const sz = attr(/<w:sz\b[^>]*>/.exec(body)?.[0] ?? "", "w:val");
    if (sz) out.sizePt = Number(sz) / 2;
    if (/<w:b\/>|<w:b w:val="(1|true)"\/>/.test(body)) out.bold = true;
    const sp = /<w:spacing\b[^>]*>/.exec(body)?.[0];
    if (sp) {
      const before = attr(sp, "w:before");
      const after = attr(sp, "w:after");
      const line = attr(sp, "w:line");
      if (before) out.beforePt = Number(before) / TWIP;
      if (after) out.afterPt = Number(after) / TWIP;
      if (line && (attr(sp, "w:lineRule") ?? "auto") === "auto") out.line = Number(line) / 240;
    }
    if (/<w:keepNext\/>/.test(body)) out.keepNext = true;
    const font = attr(/<w:rFonts\b[^>]*>/.exec(body)?.[0] ?? "", "w:ascii");
    if (font) (out.font = font), fonts.add(font);
    const outline = attr(/<w:outlineLvl\b[^>]*>/.exec(body)?.[0] ?? "", "w:val");
    if (outline) out.heading = Number(outline) + 1;
    return out;
  };
  const defaults = /<w:docDefaults>([\s\S]*?)<\/w:docDefaults>/.exec(xml)?.[1] ?? "";
  const base: ParaStyle = { sizePt: 10, bold: false, beforePt: 0, afterPt: 0, line: 1, keepNext: false, ...own(defaults) };
  const styles = new Map<string, Partial<ParaStyle> & { basedOn?: string }>();
  for (const m of xml.matchAll(/<w:style\b([^>]*)>([\s\S]*?)<\/w:style>/g)) {
    const id = attr(m[1]!, "w:styleId");
    if (!id) continue;
    const s: Partial<ParaStyle> & { basedOn?: string } = own(m[2]!);
    const based = attr(/<w:basedOn\b[^>]*>/.exec(m[2]!)?.[0] ?? "", "w:val");
    if (based) s.basedOn = based;
    const h = /^heading\s*(\d)$/i.exec(decodeXml(attr(/<w:name\b[^>]*>/.exec(m[2]!)?.[0] ?? "", "w:val") ?? ""));
    if (h) s.heading = Number(h[1]);
    styles.set(id, s);
  }
  return { base, styles };
}

function resolved(id: string, base: ParaStyle, styles: Map<string, Partial<ParaStyle> & { basedOn?: string }>): ParaStyle {
  const chain: (Partial<ParaStyle> & { basedOn?: string })[] = [];
  for (let s = styles.get(id), guard = 0; s && guard < 10; s = s.basedOn ? styles.get(s.basedOn) : undefined, guard++) chain.unshift(s);
  const normal = styles.get("Normal");
  return Object.assign({}, base, id !== "Normal" && normal && !chain.includes(normal) ? normal : {}, ...chain.map(({ basedOn: _b, ...rest }) => rest));
}

/** numId -> level -> numFmt (bullet, decimal...) from word/numbering.xml. */
function numberingOf(xml: string): Map<string, Map<number, string>> {
  const abstract = new Map<string, Map<number, string>>();
  for (const a of xml.matchAll(/<w:abstractNum\b[^>]*w:abstractNumId="(\d+)"[^>]*>([\s\S]*?)<\/w:abstractNum>/g)) {
    const lv = new Map<number, string>();
    for (const l of a[2]!.matchAll(/<w:lvl\b[^>]*w:ilvl="(\d+)"[^>]*>([\s\S]*?)<\/w:lvl>/g)) lv.set(Number(l[1]), attr(/<w:numFmt\b[^>]*>/.exec(l[2]!)?.[0] ?? "", "w:val") ?? "bullet");
    abstract.set(a[1]!, lv);
  }
  const out = new Map<string, Map<number, string>>();
  for (const n of xml.matchAll(/<w:num\b[^>]*w:numId="(\d+)"[^>]*>([\s\S]*?)<\/w:num>/g)) {
    const id = attr(/<w:abstractNumId\b[^>]*>/.exec(n[2]!)?.[0] ?? "", "w:val");
    if (id && abstract.has(id)) out.set(n[1]!, abstract.get(id)!);
  }
  return out;
}

let numbering = new Map<string, Map<number, string>>();

function paragraph(xml: string, base: ParaStyle, styles: Map<string, Partial<ParaStyle> & { basedOn?: string }>, fonts: Set<string>): DocParagraph {
  const pPr = /<w:pPr>([\s\S]*?)<\/w:pPr>/.exec(xml)?.[1] ?? "";
  const styleId = attr(/<w:pStyle\b[^>]*>/.exec(pPr)?.[0] ?? "", "w:val") ?? "Normal";
  const st = resolved(styleId, base, styles);
  const runs = [...xml.matchAll(/<w:r\b[^>]*>([\s\S]*?)<\/w:r>/g)].map((m) => m[1]!);
  const text = runs.map((r) => [...r.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>|<w:(tab|br)\b[^>]*\/>/g)].map((t) => (t[2] === "tab" ? "\t" : t[2] === "br" ? (/w:type="page"/.test(t[0]) ? "" : "\n") : decodeXml(t[1] ?? ""))).join("")).join("");
  const sizes = runs.map((r) => Number(attr(/<w:sz\b[^>]*>/.exec(r)?.[0] ?? "", "w:val") ?? 0) / 2).filter((s) => s > 0);
  let runFont: string | undefined;
  for (const r of runs) {
    const f = attr(/<w:rFonts\b[^>]*>/.exec(r)?.[0] ?? "", "w:ascii");
    if (f) fonts.add(f), (runFont ??= f);
  }
  const font = runFont ?? st.font;
  const own = /<w:spacing\b[^>]*>/.exec(pPr)?.[0] ?? "";
  const ind = /<w:ind\b[^>]*>/.exec(pPr)?.[0] ?? "";
  const numPr = /<w:numPr>([\s\S]*?)<\/w:numPr>/.exec(pPr)?.[1];
  const level = Number(attr(/<w:ilvl\b[^>]*>/.exec(numPr ?? "")?.[0] ?? "", "w:val") ?? 0);
  const ownLine = attr(own, "w:line");
  const numId = attr(/<w:numId\b[^>]*>/.exec(numPr ?? "")?.[0] ?? "", "w:val");
  const numFmt = numId ? numbering.get(numId)?.get(level) : undefined;
  const pictures = [...xml.matchAll(/<wp:extent cx="\d+" cy="(\d+)"/g)].map((m) => Number(m[1]) / 12_700);
  return {
    type: "p",
    text,
    style: styleId,
    ...(st.heading ? { heading: st.heading } : {}),
    title: styleId === "Title",
    list: Boolean(numPr),
    level,
    sizePt: sizes.length ? Math.max(...sizes) : st.sizePt,
    bold: st.bold || runs.some((r) => /<w:b\/>/.test(r)),
    beforePt: attr(own, "w:before") ? Number(attr(own, "w:before")) / TWIP : st.beforePt,
    afterPt: attr(own, "w:after") ? Number(attr(own, "w:after")) / TWIP : st.afterPt,
    line: ownLine && (attr(own, "w:lineRule") ?? "auto") === "auto" ? Number(ownLine) / 240 : st.line,
    keepNext: st.keepNext || /<w:keepNext\/>/.test(pPr),
    pageBreakBefore: /<w:pageBreakBefore\/>/.test(pPr),
    breakAfter: /<w:br w:type="page"\/>/.test(xml),
    indentPt: ind ? Number(attr(ind, "w:left") ?? attr(ind, "w:start") ?? 0) / TWIP : numPr ? 36 * (level + 1) : 0,
    pictures,
    ...(numFmt && numFmt !== "bullet" && numFmt !== "none" ? { numbered: true } : {}),
    ...(font ? { font } : {}),
  };
}

/** Reads the body of a .docx: paragraphs with their resolved sizes and spacing, tables, the page setup. */
export async function parseDocument(bytes: Uint8Array): Promise<DocModel> {
  const zip = await JSZip.loadAsync(bytes, { checkCRC32: true });
  const fonts = new Set<string>();
  const { base, styles } = stylesOf((await zip.file("word/styles.xml")?.async("string")) ?? "", fonts);
  const numberingXml = (await zip.file("word/numbering.xml")?.async("string")) ?? "";
  const xml = (await zip.file("word/document.xml")?.async("string")) ?? "";
  const body = /<w:body>([\s\S]*)<\/w:body>/.exec(xml)?.[1] ?? "";
  const sect = /<w:sectPr\b[\s\S]*?<\/w:sectPr>/g;
  const sects = [...body.matchAll(sect)].map((m) => m[0]);
  const tw = (v: string | undefined, d: number) => (v === undefined ? d : Number(v) / TWIP);
  const geometry = (sectPr: string): DocSection => {
    const pgSz = /<w:pgSz\b[^>]*>/.exec(sectPr)?.[0] ?? "";
    const pgMar = /<w:pgMar\b[^>]*>/.exec(sectPr)?.[0] ?? "";
    return {
      pageW: tw(attr(pgSz, "w:w"), 612),
      pageH: tw(attr(pgSz, "w:h"), 792),
      margins: { top: tw(attr(pgMar, "w:top"), 72), bottom: tw(attr(pgMar, "w:bottom"), 72), left: tw(attr(pgMar, "w:left"), 72), right: tw(attr(pgMar, "w:right"), 72) },
      continuous: /<w:type w:val="continuous"\/>/.test(sectPr),
    };
  };
  const sections = (sects.length ? sects : [""]).map(geometry);
  const lastSection = sections.at(-1)!;
  const blocks: DocModel["blocks"] = [];
  const blockSections: number[] = [];
  let section = 0;
  // Set right before the synchronous walk, so another parse cannot interleave.
  numbering = numberingOf(numberingXml);
  // A section ends with the paragraph that holds its sectPr; the last one sits at the end of the body.
  for (const m of body.matchAll(/<w:(p|tbl)\b[^>]*?(?:\/>|>([\s\S]*?)<\/w:\1>)/g)) {
    if (m[1] === "p") {
      const ends = /<w:sectPr\b/.test(m[0]);
      blocks.push(paragraph(m[0].replace(sect, ""), base, styles, fonts));
      blockSections.push(Math.min(section, sections.length - 1));
      if (ends) section++;
      continue;
    }
    blockSections.push(Math.min(section, sections.length - 1));
    const cols = [...m[0].matchAll(/<w:gridCol w:w="(\d+)"/g)].map((c) => Number(c[1]) / TWIP);
    const rows = [...m[0].matchAll(/<w:tr\b[^>]*>([\s\S]*?)<\/w:tr>/g)].map((r) =>
      [...r[1]!.matchAll(/<w:tc>([\s\S]*?)<\/w:tc>/g)].map((c) => [...c[1]!.matchAll(/<w:p\b[^>]*?(?:\/>|>([\s\S]*?)<\/w:p>)/g)].map((p) => paragraph(p[0], base, styles, fonts))),
    );
    const fills = [...m[0].matchAll(/<w:tr\b[^>]*>([\s\S]*?)<\/w:tr>/g)].map((r) =>
      [...r[1]!.matchAll(/<w:tc>([\s\S]*?)<\/w:tc>/g)].map((c) => {
        const fill = attr(/<w:shd\b[^>]*>/.exec(/<w:tcPr>([\s\S]*?)<\/w:tcPr>/.exec(c[1]!)?.[1] ?? "")?.[0] ?? "", "w:fill");
        return fill && fill !== "auto" ? fill : undefined;
      }),
    );
    blocks.push({ type: "table", cols, rows, fills });
  }
  const fontTable = (await zip.file("word/fontTable.xml")?.async("string")) ?? "";
  const embedded = new Set([...fontTable.matchAll(/<w:font w:name="([^"]+)">([\s\S]*?)<\/w:font>/g)].filter((f) => /<w:embed(Regular|Bold)/.test(f[2]!)).map((f) => decodeXml(f[1]!)));
  return {
    pageW: lastSection.pageW,
    pageH: lastSection.pageH,
    margins: lastSection.margins,
    blocks,
    sections,
    blockSections,
    fonts,
    embedded,
  };
}

/** Past this many characters a paragraph's lines are scaled from a sample, so a huge paragraph costs bounded memory. */
const SAMPLE_CHARS = 20_000;

function textLines(text: string, widthIn: number, sizePt: number, bold: boolean): number {
  const wrap = (t: string) => wrappedLines(t.replace(/\t/g, "    "), widthIn, sizePt, bold);
  if (text.length <= SAMPLE_CHARS) return wrap(text);
  return Math.ceil((wrap(text.slice(0, SAMPLE_CHARS)) * text.length) / SAMPLE_CHARS);
}

/**
 * Word's single line in em: about 1.15 for Arial-class fonts, 1.22 for Calibri
 * and Carlito (their ascent plus descent). At 1.15 a Calibri policy measured
 * as one page and printed on two.
 */
export function wordLineEm(font?: string): number {
  return font && /^(calibri|carlito)\b/i.test(font) ? 1.22 : 1.15;
}
const CELL_PAD_PT = 5.4;

export function paragraphHeight(p: DocParagraph, widthPt: number): { lines: number; lineH: number; height: number } {
  const lineH = p.sizePt * wordLineEm(p.font) * p.line;
  const lines = p.text.trim() ? textLines(p.text, Math.max(0.2, (widthPt - p.indentPt) / 72), p.sizePt, p.bold) : p.pictures.length ? 0 : 1;
  return { lines, lineH, height: lines * lineH + p.pictures.reduce((a, b) => a + b, 0) + p.beforePt + p.afterPt };
}

function rowHeights(t: DocTable): number[] {
  return t.rows.map((cells) =>
    Math.max(
      12,
      ...cells.map((paras, i) => paras.reduce((h, p) => h + paragraphHeight(p, (t.cols[i] ?? 72) - 2 * CELL_PAD_PT).height, 0) + 2),
    ),
  );
}

export interface PlacedBlock {
  block: DocParagraph | DocTable;
  /** Index in `blocks`. */
  index: number;
  /** Text width of the block's section, in points. */
  width: number;
  /** 0-based page of the block's first line, and of its last. */
  first: number;
  last: number;
}

export interface Pagination {
  pages: number;
  /** Points used on each page. */
  used: number[];
  /** Room on each page (page height less margins), which differs between portrait and landscape sections. */
  rooms: number[];
  /** Pages that end because a new section starts on the next page. */
  sectionEnds: Set<number>;
  placed: PlacedBlock[];
}

/** Sets the blocks on pages: paragraphs split by line, table rows never split, a heading kept with the next block. */
export function paginate(doc: DocModel): Pagination {
  const sections: PageGeometry[] = doc.sections?.length ? doc.sections : [doc];
  const roomOf = (g: PageGeometry) => g.pageH - g.margins.top - g.margins.bottom;
  const widthOf = (g: PageGeometry) => g.pageW - g.margins.left - g.margins.right;
  let current = doc.blockSections?.[0] ?? 0;
  let room = roomOf(sections[current] ?? doc);
  let width = widthOf(sections[current] ?? doc);
  const used: number[] = [0];
  const rooms: number[] = [room];
  const sectionEnds = new Set<number>();
  const placed: PlacedBlock[] = [];
  let page = 0;
  let y = 0;
  const newPage = () => {
    used[page] = y;
    page++;
    y = 0;
    used[page] = 0;
    rooms[page] = room;
  };
  doc.blocks.forEach((block, index) => {
    const s = doc.blockSections?.[index] ?? current;
    if (s !== current) {
      current = s;
      const g = sections[s] ?? doc;
      const continuous = (doc.sections?.[s] as DocSection | undefined)?.continuous ?? false;
      room = roomOf(g);
      width = widthOf(g);
      if (!continuous) {
        sectionEnds.add(page);
        newPage();
      } else rooms[page] = Math.min(rooms[page]!, room);
    }
    if (block.type === "table") {
      const first = page;
      for (const h of rowHeights(block)) {
        if (y + h > room && y > 0) newPage();
        y += h;
      }
      y += 6;
      placed.push({ block, index, width, first, last: page });
      return;
    }
    if (block.pageBreakBefore && y > 0) newPage();
    const { lines, lineH, height } = paragraphHeight(block, width);
    const next = doc.blocks[index + 1];
    const nextFirst = next ? (next.type === "table" ? (rowHeights(next)[0] ?? 0) : paragraphHeight(next, width).lineH + next.beforePt) : 0;
    if (y > 0 && (y + block.beforePt + Math.min(lineH * Math.max(1, lines), 2 * lineH) > room || (block.keepNext && y + height + nextFirst > room))) newPage();
    const first = page;
    let left = height;
    while (y + left > room) {
      left -= room - y;
      newPage();
    }
    y += left;
    placed.push({ block, index, width, first, last: page });
    if (block.breakAfter) newPage();
  });
  used[page] = y;
  return { pages: page + 1, used, rooms, sectionEnds, placed };
}

const describePage = (blocks: PlacedBlock[]) => {
  const parts: string[] = [];
  let paras = 0;
  let items = 0;
  const flush = () => {
    if (paras) parts.push(`${paras} paragraph${paras === 1 ? "" : "s"}`);
    if (items) parts.push(`list of ${items}`);
    paras = 0;
    items = 0;
  };
  for (const { block } of blocks) {
    if (block.type === "table") {
      flush();
      parts.push(`table ${block.rows.length}x${block.cols.length}`);
    } else if (block.title || block.heading) {
      flush();
      parts.push(`${block.title ? "title" : `heading ${block.heading}`} "${block.text.slice(0, 50)}"`);
    } else if (block.list) {
      if (paras) flush();
      items++;
    } else if (block.text.trim() || block.pictures.length) {
      if (items) flush();
      paras++;
    }
  }
  flush();
  return parts.join("; ") || "empty";
};

/** The level 1 findings, outline and page count of a document. */
export function checkDocument(doc: DocModel): { findings: PreviewFinding[]; outline: string[]; pages: number } {
  const findings: PreviewFinding[] = [];
  const add = (id: string, severity: PreviewFinding["severity"], location: string, message: string, fix: string) => findings.push({ id, severity, location, message, fix, level: 1 });
  const p = paginate(doc);
  const roomAt = (i: number) => p.rooms[i] ?? doc.pageH - doc.margins.top - doc.margins.bottom;
  const est = (n: number) => `page ${n} (estimated)`;
  if (p.pages > 1 && p.used[p.pages - 1]! < roomAt(p.pages - 1) * 0.12) {
    add("lonely-last-page", "warning", est(p.pages), `The last page holds only about ${Math.max(1, Math.round(p.used[p.pages - 1]! / 14))} lines.`, "Cut a few lines, or remove a page break, so the text ends on the page before.");
  }
  for (let i = 0; i < p.pages - 1; i++) {
    // A cover (the title page) and the page before a new section are short on purpose.
    if (p.sectionEnds.has(i)) continue;
    if (i === 0 && p.placed.some((b) => b.first === 0 && b.block.type === "p" && b.block.title)) continue;
    if (p.used[i]! < roomAt(i) * 0.15) add("near-empty", "warning", est(i + 1), "The page is almost empty before a page break.", "Remove the page break block before this point, or move content up.");
  }
  for (const pl of p.placed) {
    if (pl.block.type === "table") {
      const total = pl.block.cols.reduce((a, b) => a + b, 0);
      const width = pl.width;
      if (total > width + 4) add("table-too-wide", "error", est(pl.first + 1), `A table is ${Math.round(total / 72 * 10) / 10} in wide; the text width is ${Math.round(width / 72 * 10) / 10} in.`, "Use fewer columns (about six), or shorter headers.");
      if (pl.last > pl.first && pl.block.rows.length <= 15) add("table-split", "warning", est(pl.first + 1), `A ${pl.block.rows.length}-row table starts at the foot of page ${pl.first + 1} and continues on page ${pl.last + 1}.`, "Put a page break block before the table, or shorten the text above it.");
      pl.block.rows.forEach((cells, ri) =>
        cells.forEach((paras, ci) => {
          const w = (pl.block as DocTable).cols[ci] ?? 72;
          const hit = paras.flatMap((x) => x.text.split(/\s+/).map((t) => ({ t, x }))).find(({ t, x }) => t.length >= 4 && textWidth(t, x.sizePt) * 72 * (x.bold ? BOLD_WIDTH : 1) > w - 2 * CELL_PAD_PT + 1);
          if (hit) add("cell-clipped", "warning", est(pl.first + 1), `Table row ${ri + 1}, column ${ci + 1}: "${hit.t}" is wider than the column and breaks.`, "Shorten the cell or use fewer columns.");
        }),
      );
    } else if ((pl.block.heading || pl.block.title) && pl.block.keepNext === false) {
      const next = doc.blocks[pl.index + 1];
      if (next && p.placed[pl.index + 1]?.first !== pl.last) add("heading-alone", "warning", est(pl.last + 1), `The heading "${pl.block.text.slice(0, 40)}" ends page ${pl.last + 1}; its text starts on the next page.`, "Use a heading block (they keep with the next paragraph), or move a page break.");
    }
  }
  const outline = Array.from({ length: p.pages }, (_, i) => `Page ${i + 1}: ${describePage(p.placed.filter((b) => b.first === i))}`);
  return { findings, outline, pages: p.pages };
}

/** Level 1 for a document. */
export async function previewDocument(bytes: Uint8Array): Promise<PreviewDraft & { doc: DocModel }> {
  const doc = await parseDocument(bytes);
  const { findings, outline, pages } = checkDocument(doc);
  const p = paginate(doc);
  const texts = p.placed.flatMap((pl) => (pl.block.type === "p" ? [{ text: pl.block.text, location: `page ${pl.first + 1} (estimated)` }] : pl.block.rows.flat(2).map((x) => ({ text: x.text, location: `page ${pl.first + 1} (estimated)` }))));
  return { doc, count: pages, outline: [`Pages are estimated (Word's line breaks differ a little).`, ...outline], findings: [...findings, ...documentDesignFindings(doc, p), ...placeholderFindings(texts), ...fontFindings(doc.fonts, doc.embedded)] };
}

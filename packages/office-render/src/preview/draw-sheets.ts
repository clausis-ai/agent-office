import { BOLD_WIDTH, breakLines, textWidth } from "../text-measure";
import type { DeckShape } from "./deck";
import type { DocModel, DocParagraph, DocTable } from "./document";
import { chartSvg, loadRasteriser } from "./draw";
import { formatNumber } from "./numfmt";
import type { PreviewImage } from "./types";
import { colName, type CellFormat, type WorkbookModel, type WorkbookSheet } from "./workbook";

// Level 1.5 for workbooks and documents: drawn as SVG from the file's own
// parts and rasterised with resvg, like deck slides.
// - A sheet: its used range as a grid with column letters and row numbers,
//   cached values in their number formats, fills, borders, merged cells, the
//   frozen panes, and its charts drawn simply. Conditional formats, sparklines
//   and images are not drawn.
// - A document: pages set with the engine's text measurement (approximate:
//   Word's own line breaking differs a little): headings, paragraphs, lists
//   and tables. Images show as grey frames.

const esc = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
const n2 = (v: number) => Math.round(v * 100) / 100;
const hex = (c: string | undefined, fallback: string) => `#${c && /^[0-9A-F]{6}$/i.test(c) ? c : fallback}`;

/** Most rows and columns drawn of one sheet. */
export const SHEET_MAX_ROWS = 60;
export const SHEET_MAX_COLS = 26;

const HEAD_W = 34;
const HEAD_H = 18;
const PX = 96 / 72;

/** Column width in characters to pixels (Calibri 11: 7 px per digit plus 5 px padding). */
const colPx = (w: number) => (w <= 0 ? 0 : Math.trunc(w * 7 + 5));

export interface DrawnSheet {
  svg: string;
  width: number;
  height: number;
  /** Rows and columns shown, and the used range's real size. */
  shown: { rows: number; cols: number };
  used: { rows: number; cols: number };
}

/** One sheet as SVG in pixels at 100 % zoom. */
export function sheetSvg(model: WorkbookModel, sheet: WorkbookSheet): DrawnSheet {
  let usedRows = 0;
  let usedCols = 0;
  for (const c of sheet.cells) (usedRows = Math.max(usedRows, c.row)), (usedCols = Math.max(usedCols, c.col));
  for (const m of sheet.merges) (usedRows = Math.max(usedRows, m.r1)), (usedCols = Math.max(usedCols, m.c1));
  for (const ch of sheet.charts) if (ch.anchor) (usedRows = Math.max(usedRows, Math.ceil(ch.anchor.r1) + 1)), (usedCols = Math.max(usedCols, Math.ceil(ch.anchor.c1) + 1));
  // Hidden columns at the right edge (helper data) do not widen the picture.
  while (usedCols > 1 && sheet.widths.get(usedCols) === 0) usedCols--;
  const rows = Math.max(1, Math.min(usedRows + 1, SHEET_MAX_ROWS));
  const cols = Math.max(1, Math.min(usedCols + 1, SHEET_MAX_COLS));
  const widthOf = (c: number) => colPx(sheet.widths.get(c) ?? sheet.defaultWidth);
  const heightOf = (r: number) => Math.round((sheet.heights?.get(r) ?? sheet.defaultHeightPt ?? 15) * PX);
  const xs = [HEAD_W];
  for (let c = 1; c <= cols; c++) xs.push(xs[c - 1]! + widthOf(c));
  const ys = [HEAD_H];
  for (let r = 1; r <= rows; r++) ys.push(ys[r - 1]! + heightOf(r));
  const W = xs[cols]!;
  const H = ys[rows]!;
  const out: string[] = [`<rect width="${W}" height="${H}" fill="#FFFFFF"/>`];
  const grid = "#E3E5E8";
  if (sheet.gridlines !== false) {
    for (let c = 1; c <= cols; c++) out.push(`<line x1="${xs[c]}" y1="${HEAD_H}" x2="${xs[c]}" y2="${H}" stroke="${grid}" stroke-width="1"/>`);
    for (let r = 1; r <= rows; r++) out.push(`<line x1="${HEAD_W}" y1="${ys[r]}" x2="${W}" y2="${ys[r]}" stroke="${grid}" stroke-width="1"/>`);
  }
  const byPos = new Map(sheet.cells.map((c) => [`${c.row}:${c.col}`, c]));
  const mergeAt = new Map(sheet.merges.map((m) => [`${m.r0}:${m.c0}`, m]));
  const inMerge = (r: number, c: number) => sheet.merges.some((m) => r >= m.r0 && r <= m.r1 && c >= m.c0 && c <= m.c1 && !(r === m.r0 && c === m.c0));
  const fmtOf = (style: number): CellFormat => model.formats[style] ?? { sizePt: model.basePt, bold: false, wrap: false, numFmt: "General", font: "" };
  const texts: string[] = [];
  for (const cell of sheet.cells) {
    if (cell.row > rows || cell.col > cols || inMerge(cell.row, cell.col) || widthOf(cell.col) === 0) continue;
    const f = fmtOf(cell.style);
    const m = mergeAt.get(`${cell.row}:${cell.col}`);
    const c1 = Math.min(m ? m.c1 : cell.col, cols);
    const r1 = Math.min(m ? m.r1 : cell.row, rows);
    const x0 = xs[cell.col - 1]!;
    const y0 = ys[cell.row - 1]!;
    const x1 = xs[c1]!;
    const y1 = ys[r1]!;
    if (f.fill) out.push(`<rect x="${x0}" y="${y0}" width="${x1 - x0}" height="${y1 - y0}" fill="${hex(f.fill, "FFFFFF")}"/>`);
    if (f.border) {
      const b = f.border;
      const line = (ax: number, ay: number, bx: number, by: number, w = 1) => out.push(`<line x1="${ax}" y1="${ay}" x2="${bx}" y2="${by}" stroke="#4B5563" stroke-width="${w}"/>`);
      if (b.t) line(x0, y0, x1, y0);
      if (b.l) line(x0, y0, x0, y1);
      if (b.r) line(x1, y0, x1, y1);
      if (b.b) line(x0, y1, x1, y1, b.bThick ? 2 : 1);
      if (b.bDouble) line(x0, y1 - 3, x1, y1 - 3);
    }
    let text = cell.kind === "number" ? formatNumber(Number(cell.text), f.numFmt) : cell.text;
    if (!text) continue;
    const px = f.sizePt * PX;
    const bold = f.bold;
    const width = (t: string) => textWidth(t, f.sizePt) * 96 * (bold ? BOLD_WIDTH : 1);
    const align = f.align && f.align !== "general" ? f.align : cell.kind === "number" ? "right" : cell.kind === "bool" || cell.kind === "error" ? "center" : "left";
    const indent = (f.indent ?? 0) * 9;
    let room = x1 - x0 - 6 - indent;
    if (cell.kind === "number" && width(text) > room) text = "#".repeat(Math.max(1, Math.floor(room / width("#"))));
    // Left-aligned text runs on over empty cells to its right, as in Excel.
    if (cell.kind === "text" && align === "left" && !f.wrap) {
      for (let c = c1 + 1; c <= cols && width(text) > room && !byPos.get(`${cell.row}:${c}`); c++) room += widthOf(c);
    }
    const lines = f.wrap ? breakLines(text, Math.max(0.1, room / 96), f.sizePt, bold).slice(0, 6) : [text];
    const lineH = px * 1.2;
    const blockH = lines.length * lineH;
    const v = f.valign ?? "bottom";
    let ty = v === "top" ? y0 + 2 + px : v === "center" ? y0 + (y1 - y0 - blockH) / 2 + px * 0.9 : y1 - 4 - (lines.length - 1) * lineH;
    const anchor = align === "right" ? "end" : align === "center" || align === "centerContinuous" ? "middle" : "start";
    const tx = anchor === "end" ? x1 - 3 - indent : anchor === "middle" ? (x0 + x1) / 2 : x0 + 3 + indent;
    for (const ln of lines) {
      let shown = ln;
      if (!f.wrap && cell.kind === "text" && width(shown) > room) while (shown.length > 1 && width(`${shown}`) > room) shown = shown.slice(0, -1);
      texts.push(`<text x="${n2(tx)}" y="${n2(ty)}" font-size="${n2(px)}"${bold ? ' font-weight="700"' : ""}${f.italic ? ' font-style="italic"' : ""} text-anchor="${anchor}" fill="${hex(f.color, "111827")}">${esc(shown)}</text>`);
      ty += lineH;
    }
  }
  out.push(...texts);
  // Frozen panes: a darker line under the frozen rows and right of the frozen columns.
  if (sheet.freeze) {
    const m = /^([A-Z]+)(\d+)$/.exec(sheet.freeze);
    if (m) {
      let col = 0;
      for (const ch of m[1]!) col = col * 26 + ch.charCodeAt(0) - 64;
      const row = Number(m[2]);
      if (row > 1 && row - 1 <= rows) out.push(`<line x1="${HEAD_W}" y1="${ys[row - 1]}" x2="${W}" y2="${ys[row - 1]}" stroke="#6B7280" stroke-width="1.5"/>`);
      if (col > 1 && col - 1 <= cols) out.push(`<line x1="${xs[col - 1]}" y1="${HEAD_H}" x2="${xs[col - 1]}" y2="${H}" stroke="#6B7280" stroke-width="1.5"/>`);
    }
  }
  for (const ch of sheet.charts) {
    if (!ch.anchor) continue;
    const at = (v: number, edges: number[], size: (i: number) => number) => {
      const i = Math.floor(v);
      return (edges[Math.min(i, edges.length - 1)] ?? edges.at(-1)!) + (v - i) * size(i + 1);
    };
    const x = at(ch.anchor.c0, xs, widthOf);
    const y = at(ch.anchor.r0, ys, heightOf);
    const w = Math.max(80, at(ch.anchor.c1, xs, widthOf) - x);
    const h = Math.max(60, at(ch.anchor.r1, ys, heightOf) - y);
    out.push(`<rect x="${n2(x)}" y="${n2(y)}" width="${n2(w)}" height="${n2(h)}" fill="#FFFFFF" stroke="#D1D5DB"/>`);
    const shape = { kind: "chart", x: x + 6, y: y + 4, w: w - 12, h: h - 8, chart: ch } as unknown as DeckShape;
    out.push(chartSvg(shape));
  }
  // Column letters and row numbers.
  out.push(`<rect width="${W}" height="${HEAD_H}" fill="#F3F4F6"/><rect width="${HEAD_W}" height="${H}" fill="#F3F4F6"/>`);
  for (let c = 1; c <= cols; c++) if (widthOf(c) > 0) out.push(`<text x="${n2((xs[c - 1]! + xs[c]!) / 2)}" y="13" font-size="11" text-anchor="middle" fill="#6B7280">${colName(c)}</text>`);
  for (let r = 1; r <= rows; r++) out.push(`<text x="${HEAD_W - 5}" y="${n2(ys[r]! - 5)}" font-size="11" text-anchor="end" fill="#6B7280">${r}</text>`);
  out.push(`<line x1="0" y1="${HEAD_H}" x2="${W}" y2="${HEAD_H}" stroke="#D1D5DB"/><line x1="${HEAD_W}" y1="0" x2="${HEAD_W}" y2="${H}" stroke="#D1D5DB"/>`);
  return {
    svg: `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${W} ${H}" width="${W}" height="${H}" font-family="Roboto, Arial, sans-serif">${out.join("")}</svg>`,
    width: W,
    height: H,
    shown: { rows, cols },
    used: { rows: usedRows, cols: usedCols },
  };
}

// ---------------------------------------------------------------- documents

const WORD_LINE_EM = 1.15;
const CELL_PAD = 5.4;

interface DocPage {
  parts: string[];
}

/** Lines of a paragraph at its width, with the bullet or number before the first. */
function paraLines(p: DocParagraph, widthPt: number): string[] {
  if (!p.text.trim()) return p.pictures.length ? [] : [""];
  return p.text.split("\n").flatMap((t) => breakLines(t.replace(/\t/g, "    "), Math.max(0.2, (widthPt - p.indentPt) / 72), p.sizePt, p.bold));
}

/** The pages of a document as SVGs in points, set the way `paginate` estimates them. */
export function documentSvgs(doc: DocModel): string[] {
  const room = doc.pageH - doc.margins.top - doc.margins.bottom;
  const width = doc.pageW - doc.margins.left - doc.margins.right;
  const pages: DocPage[] = [{ parts: [] }];
  let y = 0;
  const page = () => pages[pages.length - 1]!;
  const newPage = () => {
    pages.push({ parts: [] });
    y = 0;
  };
  const X = doc.margins.left;
  const Y = doc.margins.top;
  const counters = new Map<number, number>();
  const textAt = (p: DocParagraph, x: number, baseline: number, text: string, anchor = "start") =>
    `<text x="${n2(x)}" y="${n2(baseline)}" font-size="${n2(p.sizePt)}"${p.bold ? ' font-weight="700"' : ""} text-anchor="${anchor}" fill="${p.heading || p.title ? "#1F2937" : "#111827"}">${esc(text)}</text>`;

  const drawPara = (p: DocParagraph, x: number, w: number, at: number, into: string[]): number => {
    const lines = paraLines(p, w);
    const lineH = p.sizePt * WORD_LINE_EM * p.line;
    let yy = at + p.beforePt;
    lines.forEach((ln, i) => {
      if (i === 0 && p.list) {
        const n = (counters.get(p.level) ?? 0) + 1;
        counters.set(p.level, n);
        into.push(textAt(p, x + p.indentPt - 14, yy + p.sizePt, p.numbered ? `${n}.` : "•", "end"));
      }
      into.push(textAt(p, x + p.indentPt, yy + p.sizePt, ln));
      yy += lineH;
    });
    for (const h of p.pictures) {
      into.push(`<rect x="${n2(x + p.indentPt)}" y="${n2(yy)}" width="${n2(Math.min(w - p.indentPt, h * 1.5))}" height="${n2(h)}" fill="#E5E7EB" stroke="#9CA3AF"/>`);
      yy += h;
    }
    return yy + p.afterPt - at;
  };

  doc.blocks.forEach((block, index) => {
    if (block.type === "table") {
      drawTable(block);
      return;
    }
    if (!block.list) counters.clear();
    if (block.pageBreakBefore && y > 0) newPage();
    const lines = paraLines(block, width);
    const lineH = block.sizePt * WORD_LINE_EM * block.line;
    const next = doc.blocks[index + 1];
    const height = lines.length * lineH + block.beforePt + block.afterPt + block.pictures.reduce((a, b) => a + b, 0);
    const nextFirst = next && next.type === "p" ? next.sizePt * WORD_LINE_EM + next.beforePt : 0;
    if (y > 0 && (y + height > room && (block.keepNext || lines.length <= 2) ? true : block.keepNext && y + height + nextFirst > room)) newPage();
    if (y + height <= room || lines.length <= 1) {
      y += drawPara(block, X, width, Y + y, page().parts);
    } else {
      // Split by lines across pages.
      let rest = { ...block };
      let restLines = lines;
      while (restLines.length) {
        const fit = Math.max(1, Math.floor((room - y - rest.beforePt) / lineH));
        const take = restLines.slice(0, fit);
        const part: DocParagraph = { ...rest, text: take.join(" "), afterPt: take.length === restLines.length ? rest.afterPt : 0, pictures: take.length === restLines.length ? rest.pictures : [] };
        y += drawPara({ ...part, text: take.join("\n") }, X, width, Y + y, page().parts);
        restLines = restLines.slice(take.length);
        if (restLines.length) {
          newPage();
          rest = { ...rest, beforePt: 0, list: false };
        }
      }
    }
    if (block.breakAfter) newPage();
  });

  function drawTable(t: DocTable) {
    const total = t.cols.reduce((a, b) => a + b, 0) || width;
    const scale = total > width ? width / total : 1;
    const cols = t.cols.map((c) => c * scale);
    t.rows.forEach((cells, ri) => {
      const h = Math.max(14, ...cells.map((paras, ci) => paras.reduce((a, p) => a + paraLines(p, (cols[ci] ?? 72) - 2 * CELL_PAD).length * p.sizePt * WORD_LINE_EM * p.line + p.beforePt + p.afterPt, 0) + 4));
      if (y + h > room && y > 0) newPage();
      let x = X;
      cells.forEach((paras, ci) => {
        const w = cols[ci] ?? 72;
        const fill = t.fills?.[ri]?.[ci];
        page().parts.push(`<rect x="${n2(x)}" y="${n2(Y + y)}" width="${n2(w)}" height="${n2(h)}" fill="${fill ? hex(fill, "FFFFFF") : "none"}" stroke="#9CA3AF" stroke-width="0.5"/>`);
        let yy = Y + y + 2;
        for (const p of paras) {
          const right = /^[-+(]?[\d\s.,]+[%)]?(\s?\S{0,4})?$/.test(p.text.trim()) && ri > 0;
          if (right) {
            page().parts.push(textAt(p, x + w - CELL_PAD, yy + p.beforePt + p.sizePt, p.text.trim(), "end"));
            yy += p.sizePt * WORD_LINE_EM * p.line + p.beforePt + p.afterPt;
          } else yy += drawPara(p, x + CELL_PAD, w - 2 * CELL_PAD, yy, page().parts);
        }
        x += w;
      });
      y += h;
    });
    y += 6;
  }

  return pages.map(
    (pg) =>
      `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${n2(doc.pageW)} ${n2(doc.pageH)}" width="${n2(doc.pageW)}" height="${n2(doc.pageH)}" font-family="Roboto, Arial, sans-serif"><rect width="${n2(doc.pageW)}" height="${n2(doc.pageH)}" fill="#FFFFFF"/>${pg.parts.join("")}</svg>`,
  );
}

/** Rasterises SVGs (one per page) within the byte budget, shrinking once before dropping pages. */
export async function rasterisePages(svgs: { page: number; svg: string; aspect: number }[], opts: { width: number; maxBytes: number }): Promise<PreviewImage[] & { rasteriser?: string; msPerPage?: number }> {
  const r = await loadRasteriser();
  let images: PreviewImage[] = [];
  const t0 = Date.now();
  for (let width = opts.width; width >= 300; width = Math.round(width * 0.7)) {
    images = svgs.map((s) => ({ page: s.page, png: r.render(s.svg, width), width, height: Math.round(width * s.aspect) }));
    if (images.reduce((a, x) => a + x.png.length, 0) <= opts.maxBytes) break;
  }
  const ms = Date.now() - t0;
  while (images.reduce((a, x) => a + x.png.length, 0) > opts.maxBytes) images.pop();
  return Object.assign(images, { rasteriser: r.name, msPerPage: svgs.length ? Math.round(ms / svgs.length) : 0 });
}

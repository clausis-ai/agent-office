import JSZip from "jszip";
import { pdfWords, type PdfPage } from "./deck-layout";
import type { OfficeTools } from "./tools";
import { decodeXml, resolveTarget } from "./xml";

// Workbook layout scan: the deck scan's twin for sheets. When a
// cell's text is wider than its column and the next cell is not empty,
// LibreOffice clips it at the cell edge and leaves the cut glyphs out of the
// PDF altogether; a number too wide for its column prints as "###". Neither is
// visible to the formula scan or the compiler's width estimate, so this counts,
// for every word of every printed text cell, whether LibreOffice drew it whole.
//
// Words are whitespace tokens, matched as a multiset over the whole document:
// a word clipped in one cell but drawn whole in another still shows up as one
// missing occurrence. Only plain text cells are checked (shared and inline
// strings); formula results and numbers have no reliable display text before
// recalc, which is what the "###" count covers. Hidden sheets, rows and
// columns are left out because they never print.

export interface WorkbookTextCell {
  sheet: string;
  ref: string;
  text: string;
}

export interface WorkbookLayoutScan {
  /** Words of a printed text cell that never appear whole on the rendered pages (clipped at the cell edge). */
  clipped: { sheet: string; ref: string; word: string }[];
  /** "###" placeholders: a number or date wider than its column. */
  hashes: number;
}

const attr = (tag: string, name: string) => new RegExp(`\\b${name}="([^"]*)"`).exec(tag)?.[1];
const textRuns = (xml: string) => [...xml.matchAll(/<t(?:\s[^>]*)?>([^<]*)<\/t>/g)].map((m) => decodeXml(m[1]!)).join("");

/** "AB12" -> 28 (1-based column). */
function columnOf(ref: string): number {
  let n = 0;
  for (const ch of /^[A-Z]+/.exec(ref)?.[0] ?? "") n = n * 26 + ch.charCodeAt(0) - 64;
  return n;
}

async function sheetParts(zip: JSZip): Promise<{ name: string; part: string }[]> {
  const book = (await zip.file("xl/workbook.xml")?.async("string")) ?? "";
  const rels = (await zip.file("xl/_rels/workbook.xml.rels")?.async("string")) ?? "";
  const targets = new Map<string, string>();
  for (const m of rels.matchAll(/<Relationship\b[^>]*>/g)) {
    const id = attr(m[0], "Id");
    const target = attr(m[0], "Target");
    if (id && target) targets.set(id, resolveTarget("xl/workbook.xml", target));
  }
  const out: { name: string; part: string }[] = [];
  for (const m of book.matchAll(/<sheet\b[^>]*>/g)) {
    const state = attr(m[0], "state");
    const part = targets.get(attr(m[0], "r:id") ?? "");
    if (part && state !== "hidden" && state !== "veryHidden") out.push({ name: decodeXml(attr(m[0], "name") ?? ""), part });
  }
  return out;
}

/** Every non-empty plain text cell on a visible sheet, row and column. */
export async function workbookTextCells(xlsx: Uint8Array): Promise<WorkbookTextCell[]> {
  const zip = await JSZip.loadAsync(xlsx);
  const sst = (await zip.file("xl/sharedStrings.xml")?.async("string")) ?? "";
  const shared = [...sst.matchAll(/<si>([\s\S]*?)<\/si>/g)].map((m) => textRuns(m[1]!.replace(/<rPh\b[\s\S]*?<\/rPh>/g, "")));
  const cells: WorkbookTextCell[] = [];
  for (const { name, part } of await sheetParts(zip)) {
    const xml = (await zip.file(part)?.async("string")) ?? "";
    const hiddenCols = new Set<number>();
    for (const m of xml.matchAll(/<col\b[^>]*>/g)) {
      if (attr(m[0], "hidden") !== "1" && attr(m[0], "hidden") !== "true") continue;
      for (let c = Number(attr(m[0], "min")); c <= Number(attr(m[0], "max")); c++) hiddenCols.add(c);
    }
    for (const row of xml.matchAll(/<row\b([^>]*)>([\s\S]*?)<\/row>/g)) {
      if (/\bhidden="(1|true)"/.test(row[1]!)) continue;
      for (const c of row[2]!.matchAll(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
        const ref = attr(c[1]!, "r") ?? "";
        if (hiddenCols.has(columnOf(ref))) continue;
        const type = attr(c[1]!, "t");
        const body = c[2] ?? "";
        let text = "";
        if (type === "s") text = shared[Number(/<v>(\d+)<\/v>/.exec(body)?.[1] ?? -1)] ?? "";
        else if (type === "inlineStr") text = textRuns(/<is>([\s\S]*?)<\/is>/.exec(body)?.[1] ?? "");
        if (text.trim()) cells.push({ sheet: name, ref, text });
      }
    }
  }
  return cells;
}

/** Pure part of the scan: which text-cell words the rendered pages lack, and how many "###" they show. */
export function scanWorkbookLayout(cells: readonly WorkbookTextCell[], pages: readonly PdfPage[]): WorkbookLayoutScan {
  const drawn = new Map<string, number>();
  let hashes = 0;
  for (const page of pages) {
    for (const w of page.words) {
      if (/^#{2,}$/.test(w.text)) hashes++;
      drawn.set(w.text, (drawn.get(w.text) ?? 0) + 1);
    }
  }
  const clipped: WorkbookLayoutScan["clipped"] = [];
  for (const cell of cells) {
    for (const word of cell.text.split(/\s+/).filter(Boolean)) {
      const left = drawn.get(word) ?? 0;
      if (left > 0) drawn.set(word, left - 1);
      else clipped.push({ sheet: cell.sheet, ref: cell.ref, word });
    }
  }
  return { clipped, hashes };
}

/** The workbook's clipped text and "###" cells as LibreOffice printed them (`pdf` = `renderToPngs(xlsx, "xlsx").pdf`). */
export async function workbookLayoutScan(xlsx: Uint8Array, pdf: Uint8Array, tools: OfficeTools): Promise<WorkbookLayoutScan> {
  return scanWorkbookLayout(await workbookTextCells(xlsx), await pdfWords(pdf, tools));
}

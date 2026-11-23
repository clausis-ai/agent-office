import JSZip from "jszip";
import { type DeckModel, type DeckShape, type DeckSlide, tableRowHeights } from "./deck";
import type { DocModel, DocTable, Pagination } from "./document";
import type { PreviewFinding } from "./types";
import type { WorkbookModel } from "./workbook";

// Design-quality checks (level 1): what reviewers mark down when they compare
// two business files side by side, measured from the file. Each finding names
// the spec field that fixes it. Ids: table-no-total, money-no-currency,
// sparse-slide, single-element, monotone-deck, pale-header, page-spill.

type Add = (id: string, location: string, message: string, fix: string) => void;

function collector(out: PreviewFinding[]): Add {
  return (id, location, message, fix) => out.push({ id, severity: "warning", location, message, fix, level: 1 });
}

/** A total row's first cell: "Total", "Q3 total", "Összesen", "Summe", ... */
export const TOTAL_WORDS = /\b(total|totals|sum|subtotal|grand total)\b|összesen|summe|gesamt|celkem|spolu|razem|skupaj|ukupno|общо|totale|totaal/i;
/** Words that make a column or row about money. */
const MONEY_WORDS = /\b(revenue|sales|cost|costs|budget|actual|amount|price|prices|cash|spend|profit|income|expense|expenses|salary|salaries|rent|invoice|turnover|margin|ebitda|arr|mrr|fee|fees|balance|payment)\b|bevétel|költség|összeg/i;
/** A workbook's bottom line: a result, not a total of a list ("Net profit", "Break-even units"). */
const BOTTOM_LINE = /\b(profit|loss|ebitda|ebit|break-even|breakeven|net income|result|margin)\b|eredmény|nyereség|veszteség|fedezet/i;
/** A number format with a quoted unit that is not a currency (`#,##0 "units"`, `0 "kg"`): a count, not money. */
const unitFormat = (numFmt: string) => /"[^"]*\p{L}[^"]*"/u.test(numFmt) && !CURRENCY.test(numFmt);
/** A currency code or symbol in a text or number format. */
const CURRENCY = /[$€£¥₽₹]|\b(EUR|USD|GBP|HUF|CHF|CZK|PLN|RON|SEK|NOK|DKK|JPY|CAD|AUD|Ft|Kč|zł|lei|kr)\b/;
/** Counts, shares and rates: never money. */
const NOT_MONEY = /%|percent|share|rate|ratio|growth|count|qty|quantity|units|head ?count|people|days|hours|months|score/i;

const isFigureText = (t: string) => /^[-+(]?[$€£]?\s?\d[\d.,\s ]*\)?\s?(%|[A-Za-z€$£]{0,3})?$/.test(t.trim());
const isPlaceholder = (t: string) => /^\s*\[\[[^\]]+\]\]\s*$/.test(t);

/**
 * True when a table (header row first) holds amounts and has no totals row: at
 * least two body rows, a money column (by its header) of figures or
 * placeholders, and a last row that does not open with a total word.
 */
export function needsTotal(rows: readonly (readonly string[])[]): boolean {
  if (rows.length < 3) return false;
  const [head, ...body] = rows;
  if (TOTAL_WORDS.test(body[body.length - 1]?.[0] ?? "")) return false;
  // Rows that are different measures (revenue, volume, margin) do not add up.
  if (/metric|measure|kpi|indicator|item$/i.test(head?.[0] ?? "")) return false;
  return (head ?? []).some((h, ci) => {
    if (ci === 0 || NOT_MONEY.test(h) || !(MONEY_WORDS.test(h) || CURRENCY.test(h))) return false;
    const cells = body.map((r) => r[ci] ?? "").filter((t) => t.trim() !== "");
    return cells.length >= 2 && cells.every((t) => isFigureText(t) || isPlaceholder(t));
  });
}

/** Money columns of figures with no currency in the cells or their header. */
function moneyWithoutCurrency(rows: readonly (readonly string[])[]): boolean {
  const [head, ...body] = rows;
  return (head ?? []).some((h, ci) => {
    if (ci === 0 || NOT_MONEY.test(h) || !MONEY_WORDS.test(h) || CURRENCY.test(h)) return false;
    const cells = body.map((r) => r[ci] ?? "").filter((t) => isFigureText(t));
    return cells.length >= 2 && cells.every((t) => !CURRENCY.test(t));
  });
}

// ---------------------------------------------------------------- decks

const tableRows = (s: DeckShape) => s.table?.rows.map((r) => r.cells.map((c) => c.paras.map((p) => p.text).join(" ").trim())) ?? [];

/**
 * A content slide: not the first slide and not on a dark background (cover,
 * section and closing slides are dark in our decks and in most others).
 */
const isContent = (slide: DeckSlide, deck: DeckModel) => slide.n !== deck.slides[0]?.n && !(slide.background && lum(slide.background) < 0.3);

/** What a slide is built from, for the rhythm check: table, chart, cards, bullets or text. */
export function slideLayout(slide: DeckSlide): string {
  const own = slide.shapes.filter((s) => !s.inherited && s.ph !== "title" && s.ph !== "sldNum");
  if (own.some((s) => s.kind === "table")) return "table";
  if (own.some((s) => s.kind === "chart")) return "chart";
  if (own.filter((s) => s.kind === "shape" && s.fill).length >= 2) return "cards";
  if (own.some((s) => s.paras.some((p) => p.bullet))) return "bullets";
  return "text";
}

/** Below this share of the body height a slide's content reads as a sliver in an empty slide. */
export const SPARSE_SHARE = 0.25;

export function deckDesignFindings(deck: DeckModel): PreviewFinding[] {
  const out: PreviewFinding[] = [];
  const add = collector(out);
  const at = (n: number) => `slide ${n}`;
  const sp = (n: number) => `slides[${n - 1}]`;
  const content = deck.slides.filter((s) => !s.hidden && isContent(s, deck));
  for (const slide of content) {
    const own = slide.shapes.filter((s) => !s.inherited && s.ph !== "title" && s.ph !== "sldNum" && s.ph !== "ftr" && s.ph !== "dt");
    for (const s of own.filter((x) => x.table)) {
      const rows = tableRows(s);
      if (needsTotal(rows)) add("table-no-total", at(slide.n), "A table of amounts has no totals row.", `Set "total": true on ${sp(slide.n)} (the compiler adds the sums, or [[Total ...]] for placeholder columns).`);
      if (moneyWithoutCurrency(rows)) add("money-no-currency", at(slide.n), "Money figures show no currency.", `Set "currency" (e.g. "EUR") on ${sp(slide.n)}, or name it in the column header ("Budget (EUR)").`);
    }
    // How much of the body the slide's own content covers (bounding box of every drawn element).
    const drawn = own.filter((s) => s.w > 0 && s.h > 0 && (s.kind !== "text" || s.paras.some((p) => p.text.trim())));
    const bodyTop = deck.heightPt * 0.2;
    const bodyH = deck.heightPt * 0.9 - bodyTop;
    if (drawn.length === 1 && drawn[0]!.kind === "text" && drawn[0]!.paras.filter((p) => p.text.trim()).length <= 1) {
      add("single-element", at(slide.n), "The slide holds one short text and nothing else.", `Merge ${sp(slide.n)} into a neighbouring slide (a chart takeaway, a card, the closing subtitle). Do not add words the request does not give.`);
    } else if (drawn.length) {
      const top = Math.min(...drawn.map((s) => s.y));
      // A table's frame can be shorter than its rows (they grow to their text): measure the rows.
      const bottom = Math.max(...drawn.map((s) => s.y + (s.table ? Math.max(s.h, tableRowHeights(s).reduce((a, b) => a + b, 0)) : s.h)));
      if ((bottom - top) / bodyH < SPARSE_SHARE) add("sparse-slide", at(slide.n), `The content fills about ${Math.round(((bottom - top) / bodyH) * 100)}% of the slide height; the rest is empty.`, `Give ${sp(slide.n)} a structured kind (cards with fields, a decision, stats beside a chart), or merge it with the next slide.`);
    }
  }
  // Rhythm: three content slides in a row with the same build read as one long list.
  for (let i = 0; i + 2 < content.length; i++) {
    const kinds = content.slice(i, i + 3).map(slideLayout);
    if (kinds[0] === kinds[1] && kinds[1] === kinds[2] && (kinds[0] === "bullets" || kinds[0] === "table")) {
      add("monotone-deck", `slides ${content[i]!.n}-${content[i + 2]!.n}`, `Three ${kinds[0]} slides in a row.`, "Vary the slides: cards for risks or next steps (Owner, Due), a decision slide for the ask, stats or a chart for figures.");
      i += 2;
    }
  }
  return out;
}

// ---------------------------------------------------------------- documents

export function documentDesignFindings(doc: DocModel, p: Pagination): PreviewFinding[] {
  const out: PreviewFinding[] = [];
  const add = collector(out);
  const room = doc.pageH - doc.margins.top - doc.margins.bottom;
  // A short document that spills a little onto a second page (the lonely-last-page check covers the last few lines).
  const breaks = doc.blocks.some((b) => b.type === "p" && (b.pageBreakBefore || b.breakAfter));
  if (!breaks && p.pages === 2 && p.used[1]! >= room * 0.12 && p.used[1]! < room * 0.35) {
    add("page-spill", "page 2 (estimated)", `A short document runs about ${Math.round((p.used[1]! / room) * 100)}% into a second page.`, "Fit it on one page: merge short sections, turn a list of label: value lines into a two-column table, or cut repeated lines.");
  }
  let n = 0;
  for (const pl of p.placed) {
    if (pl.block.type !== "table") continue;
    n++;
    const rows = (pl.block as DocTable).rows.map((cells) => cells.map((paras) => paras.map((x) => x.text).join(" ").trim()));
    if (needsTotal(rows)) add("table-no-total", `page ${pl.first + 1} (estimated)`, `Table ${n} lists amounts with no totals row.`, `Set "total": true on that table block (the compiler adds the sums).`);
    if (moneyWithoutCurrency(rows)) add("money-no-currency", `page ${pl.first + 1} (estimated)`, `Table ${n} shows money figures with no currency.`, `Set "currency" on that table block, or name it in the column header.`);
  }
  return out;
}

// ---------------------------------------------------------------- workbooks

/** Fill colour (6-digit hex) of every cellXfs entry; undefined for none. */
async function cellFills(bytes: Uint8Array): Promise<(string | undefined)[]> {
  const xml = (await (await JSZip.loadAsync(bytes)).file("xl/styles.xml")?.async("string")) ?? "";
  const fills = [...(/<fills[^>]*>([\s\S]*?)<\/fills>/.exec(xml)?.[1] ?? "").matchAll(/<fill>[\s\S]*?<\/fill>/g)].map((m) => /<fgColor rgb="[0-9A-Fa-f]{2}([0-9A-Fa-f]{6})"/.exec(m[0])?.[1]?.toUpperCase());
  const xfs = [...(/<cellXfs[^>]*>([\s\S]*?)<\/cellXfs>/.exec(xml)?.[1] ?? "").matchAll(/<xf\b[^>]*?(?:\/>|>[\s\S]*?<\/xf>)/g)];
  return xfs.map((m) => fills[Number(/fillId="(\d+)"/.exec(m[0])?.[1] ?? 0)]);
}

function lum(hex: string): number {
  const ch = [0, 2, 4].map((i) => {
    const v = Number.parseInt(hex.slice(i, i + 2), 16) / 255;
    return v <= 0.03928 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4;
  });
  return 0.2126 * ch[0]! + 0.7152 * ch[1]! + 0.0722 * ch[2]!;
}

export async function workbookDesignFindings(model: WorkbookModel, bytes: Uint8Array): Promise<PreviewFinding[]> {
  const out: PreviewFinding[] = [];
  const add = collector(out);
  const fills = await cellFills(bytes);
  for (const sheet of model.sheets.filter((s) => !s.hidden)) {
    const loc = (ref?: string) => (ref ? `sheet "${sheet.name}"!${ref}` : `sheet "${sheet.name}"`);
    const byRow = new Map<number, typeof sheet.cells>();
    for (const c of sheet.cells) byRow.set(c.row, [...(byRow.get(c.row) ?? []), c]);
    const fmt = (c: (typeof sheet.cells)[number]) => model.formats[c.style];
    const amounts = sheet.cells.filter((c) => c.kind === "number" && /#,##0/.test(fmt(c)?.numFmt ?? "") && !/%/.test(fmt(c)?.numFmt ?? "") && !unitFormat(fmt(c)?.numFmt ?? ""));
    const texts = sheet.cells.filter((c) => c.kind === "text").map((c) => c.text);
    // Headers: a row of 3+ bold text cells right above a row with figures.
    for (const [row, cells] of byRow) {
      const bold = cells.filter((c) => c.kind === "text" && fmt(c)?.bold);
      if (bold.length < 3 || bold.length < cells.filter((c) => c.kind !== "empty").length) continue;
      const below = byRow.get(row + 1) ?? [];
      if (!below.some((c) => c.kind === "number" || c.formula)) continue;
      const pale = bold.every((c) => !fills[c.style] || lum(fills[c.style]!) > 0.6);
      if (pale) add("pale-header", loc(bold[0]!.ref), "The table header has no fill or a pale one; it does not stand out from the data.", "Give the header cells role \"header\" with no fill of their own (the compiler draws the dark band), or use a table.");
    }
    if (amounts.length >= 3) {
      const withoutCurrency = amounts.filter((c) => !CURRENCY.test(fmt(c)?.numFmt ?? ""));
      const moneySheet = texts.some((t) => MONEY_WORDS.test(t));
      if (moneySheet && withoutCurrency.length >= amounts.length / 2) {
        add("money-no-currency", loc(withoutCurrency[0]!.ref), `${withoutCurrency.length} money cells show no currency.`, "Name the currency in the row label or column header (\"Opening cash (EUR)\"); the compiler then shows it in every amount. With no currency in the request, add a [[Currency]] input.");
      }
      const hasTotal = texts.some((t) => TOTAL_WORDS.test(t) || BOTTOM_LINE.test(t)) || sheet.cells.some((c) => c.formula && /\b(SUM|SUBTOTAL)\(/i.test(c.formula));
      const hasTable = sheet.tables.length > 0;
      if (moneySheet && !hasTotal && !hasTable) add("table-no-total", loc(), "The amounts have no total row.", "Add one Total row under the lines (role \"total\", SUM formulas), and nothing under it but notes.");
    }
  }
  return out;
}

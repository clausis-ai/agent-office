import { EditError, matchText } from "../errors";
import { numToCol, parseRef, quoteSheet, splitSheetRef } from "../refs";
import { applySplices, decodeXml, descendants, escapeText, inner, kid, kids, parseXml, startTag, withAttr, type Splice, type XmlNode } from "../xml";
import type { Book, SheetInfo } from "./book";

// update_chart for workbook charts: point a native chart at other cells (a
// series at another column, new categories), rename its series and set its
// title. Only the chart part changes; formatting (colours, axes, labels)
// stays. The caches are rebuilt from the cells afterwards (refreshChartCaches).

export interface WorkbookChartUpdate {
  sheet: string;
  chart: number | string;
  title?: string;
  categories?: string;
  series?: { values: string; name?: string }[];
}

const CHART_REL = "chart";
const DRAWING_REL = "drawing";
const GROUPS = /^(bar|bar3D|line|line3D|pie|pie3D|doughnut|area|area3D|radar|scatter)Chart$/;

/** The chart parts of a sheet, in drawing order, with their titles. */
export function sheetCharts(book: Book, sheet: SheetInfo): { part: string; title: string }[] {
  const pkg = book.pkg;
  const out: { part: string; title: string }[] = [];
  for (const d of pkg.related(sheet.part, DRAWING_REL)) {
    const xml = pkg.text(d.name);
    if (!xml) continue;
    const rels = new Map(pkg.related(d.name, CHART_REL).map((r) => [r.id, r.name]));
    for (const m of xml.matchAll(/<c:chart\b[^>]*\br:id="([^"]+)"/g)) {
      const part = rels.get(m[1]!);
      if (part && pkg.has(part)) out.push({ part, title: chartTitle(pkg.need(part)) });
    }
  }
  return out;
}

function chartTitle(xml: string): string {
  const title = /<c:title>([\s\S]*?)<\/c:title>/.exec(xml)?.[1] ?? "";
  return decodeXml([...title.matchAll(/<a:t>([\s\S]*?)<\/a:t>/g)].map((m) => m[1]).join(""));
}

/**
 * A range for a series: an A1 range ("B4:B9", "Data!B4:B9") as given, or a
 * column header text: that column, over the rows `like` covers (the series it
 * replaces), else the rows under the header down to the last filled cell.
 */
function seriesRange(book: Book, sheet: SheetInfo, values: string, like: string | undefined): { f: string; header?: string } {
  const plain = values.replace(/\$/g, "");
  if (/^(?:'[^']+'|[^!]+)!/.test(plain) || /^[A-Za-z]{1,3}\d+(?::[A-Za-z]{1,3}\d+)?$/.test(plain)) {
    const { sheet: s, range } = splitSheetRef(plain);
    const [a, b] = range.split(":");
    const abs = (r: string) => r.replace(/^([A-Za-z]{1,3})(\d+)$/, (_m, c: string, n: string) => `$${c.toUpperCase()}$${n}`);
    return { f: `${quoteSheet(s ?? sheet.name)}!${abs(a!)}${b ? `:${abs(b)}` : ""}` };
  }
  const cells = book.cells(sheet);
  const texts = cells.filter((c) => !c.formula && c.text.trim());
  const hit = matchText(values, texts.map((c) => c.text));
  if (!hit.length) throw new EditError(`No column headed "${values}" on '${sheet.name}'; give an A1 range or one of these headers`, [...new Set(texts.map((c) => c.text))].slice(0, 12));
  const head = parseRef(texts[hit[0]!]!.ref)!;
  const col = numToCol(head.col);
  let first = head.row + 1;
  let last = head.row + 1;
  const old = like ? splitSheetRef(like.replace(/\$/g, "")).range.split(":") : [];
  if (old.length === 2) {
    first = parseRef(old[0]!)!.row;
    last = parseRef(old[1]!)!.row;
  } else {
    for (const c of cells) {
      const p = parseRef(c.ref)!;
      if (p.col === head.col && p.row > head.row && c.text !== "") last = Math.max(last, p.row);
    }
  }
  return { f: `${quoteSheet(sheet.name)}!$${col}$${first}:$${col}$${last}`, header: texts[hit[0]!]!.text };
}

const emptyRef = (p: string, kind: "num" | "str", f: string, format = "General") =>
  kind === "num"
    ? `<${p}:numRef><${p}:f>${escapeText(f)}</${p}:f><${p}:numCache><${p}:formatCode>${escapeText(format)}</${p}:formatCode><${p}:ptCount val="0"/></${p}:numCache></${p}:numRef>`
    : `<${p}:strRef><${p}:f>${escapeText(f)}</${p}:f><${p}:strCache><${p}:ptCount val="0"/></${p}:strCache></${p}:strRef>`;

function titleXml(p: string, xml: string, title: XmlNode | undefined, text: string): string {
  // Keeps the run properties of the old title (size, bold) on the new text.
  const old = title ? xml.slice(title.start, title.end) : "";
  const pPr = /<a:pPr>[\s\S]*?<\/a:pPr>|<a:pPr\/>/.exec(old)?.[0] ?? "";
  const rPr = /<a:rPr\b[^>]*\/>|<a:rPr\b[^>]*>[\s\S]*?<\/a:rPr>/.exec(old)?.[0] ?? "";
  const overlay = title ? (/<c:overlay\b[^>]*\/>/.exec(old)?.[0] ?? "") : `<${p}:overlay val="0"/>`;
  const layout = /<c:layout\b[^>]*\/>|<c:layout>[\s\S]*?<\/c:layout>/.exec(old)?.[0] ?? "";
  return `<${p}:title><${p}:tx><${p}:rich><a:bodyPr/><a:lstStyle/><a:p>${pPr}<a:r>${rPr}<a:t>${escapeText(text)}</a:t></a:r></a:p></${p}:rich></${p}:tx>${layout}${overlay}</${p}:title>`;
}

/** Rewrites one chart part; returns what changed, in words. */
export function updateWorkbookChart(book: Book, op: WorkbookChartUpdate, needSheet: (name: string) => SheetInfo): { part: string; summary: string; sheets: string[] } {
  const sheet = needSheet(op.sheet);
  const charts = sheetCharts(book, sheet);
  const names = charts.map((c, i) => `chart ${i + 1}${c.title ? `: "${c.title}"` : ""}`);
  if (!charts.length) throw new EditError(`Sheet '${sheet.name}' has no chart`, book.sheets().filter((s) => sheetCharts(book, s).length).map((s) => `sheet '${s.name}' has a chart`));
  let index: number;
  if (typeof op.chart === "number") {
    index = op.chart - 1;
    if (!charts[index]) throw new EditError(`Sheet '${sheet.name}' has ${charts.length} chart${charts.length === 1 ? "" : "s"}, not ${op.chart}`, names);
  } else {
    const hit = matchText(op.chart, charts.map((c) => c.title));
    if (!hit.length) throw new EditError(`No chart titled "${op.chart}" on '${sheet.name}'`, names);
    index = hit[0]!;
  }
  if (op.title === undefined && op.categories === undefined && !op.series?.length) throw new EditError("Give title, categories or series");
  const { part } = charts[index]!;
  const xml = book.pkg.need(part);
  const root = parseXml(xml);
  const space = root.children[0]!;
  const p = space.name.split(":")[0] || "c";
  const chartNode = kid(space, "chart")!;
  const groups = descendants(chartNode, "plotArea").flatMap((pa) => pa.children.filter((c) => GROUPS.test(c.local)));
  const sers = groups.flatMap((g) => kids(g, "ser"));
  const splices: Splice[] = [];
  const said: string[] = [];
  const used = new Set<string>();
  const fOf = (n: XmlNode | undefined) => {
    const f = n ? descendants(n, "f")[0] : undefined;
    return f ? decodeXml(inner(xml, f)) : undefined;
  };

  if (op.title !== undefined) {
    const title = kid(chartNode, "title");
    const text = titleXml(p, xml, title, op.title);
    if (title) splices.push({ start: title.start, end: title.end, text });
    else splices.push({ start: chartNode.openEnd, end: chartNode.openEnd, text });
    const deleted = kid(chartNode, "autoTitleDeleted");
    if (deleted) splices.push({ start: deleted.start, end: deleted.end, text: withAttr(startTag(xml, deleted), "val", "0") });
    said.push(`title "${op.title}"`);
  }

  const setRef = (node: XmlNode | undefined, kind: "num" | "str", f: string, where: (text: string) => void) => {
    const ref = node ? (kid(node, "numRef") ?? kid(node, "strRef")) : undefined;
    if (ref) {
      const fNode = kid(ref, "f");
      if (fNode) {
        splices.push({ start: fNode.openEnd, end: fNode.closeStart, text: escapeText(f) });
        return;
      }
    }
    const fc = ref ? descendants(ref, "formatCode")[0] : undefined;
    where(emptyRef(p, kind, f, fc ? inner(xml, fc) : "General"));
  };

  if (op.categories !== undefined) {
    const { f } = seriesRange(book, sheet, op.categories, sers[0] ? fOf(kid(sers[0], "cat")) : undefined);
    for (const s of sers) {
      const cat = kid(s, "cat") ?? kid(s, "xVal");
      if (cat) setRef(cat, "str", f, (text) => splices.push({ start: cat.openEnd, end: cat.closeStart, text }));
      else {
        const val = kid(s, "val") ?? kid(s, "yVal");
        if (val) splices.push({ start: val.start, end: val.start, text: `<${p}:cat>${emptyRef(p, "str", f)}</${p}:cat>` });
      }
    }
    used.add(splitSheetRef(f).sheet?.replace(/^'|'$/g, "") ?? sheet.name);
    said.push(`categories ${f}`);
  }

  if (op.series?.length) {
    if (op.series.length > sers.length) throw new EditError(`The chart has ${sers.length} series; give at most ${sers.length} (add_sheet with a new chart for more)`, sers.map((s, i) => `series ${i + 1}: ${fOf(kid(s, "val") ?? kid(s, "yVal")) ?? "?"}`));
    op.series.forEach((given, i) => {
      const s = sers[i]!;
      const val = kid(s, "val") ?? kid(s, "yVal");
      if (!val) throw new EditError("A chart series has no values to update");
      const { f, header } = seriesRange(book, sheet, given.values, fOf(val));
      setRef(val, "num", f, (text) => splices.push({ start: val.openEnd, end: val.closeStart, text }));
      used.add(splitSheetRef(f).sheet?.replace(/^'|'$/g, "") ?? sheet.name);
      const name = given.name ?? header;
      if (name !== undefined) {
        const tx = kid(s, "tx");
        const text = `<${p}:tx><${p}:v>${escapeText(name)}</${p}:v></${p}:tx>`;
        if (tx) splices.push({ start: tx.start, end: tx.end, text });
        else {
          const order = kid(s, "order");
          if (order) splices.push({ start: order.end, end: order.end, text });
        }
      }
      said.push(`series ${i + 1} ${name ? `"${name}" ` : ""}${f}`);
    });
    // Series beyond the given ones go: the chart shows what was asked.
    for (const s of sers.slice(op.series.length)) splices.push({ start: s.start, end: s.end, text: "" });
    if (sers.length > op.series.length) said.push(`${sers.length - op.series.length} other series removed`);
  }

  book.pkg.write(part, applySplices(xml, splices));
  return { part, summary: `'${sheet.name}' chart ${index + 1}: ${said.join(", ")}`, sheets: [...used] };
}

import { EditError } from "../errors";
import { OfficePackage } from "../package";
import { numToCol, quoteSheet, splitSheetRef } from "../refs";
import { applySplices, attr, descendants, escapeText, kid, kids, parseXml, startTag, withAttr, type Splice, type XmlNode } from "../xml";
import { Book } from "../xlsx/book";
import { writeCell } from "../xlsx/cells";

// New data for a native chart: series names, categories and values go into
// the chart XML (formulas and caches) and into the embedded workbook behind
// it, so "Edit data" in PowerPoint shows the same numbers. Series formatting
// (colours, labels, markers) stays; an added series takes the chart's next
// automatic colour.

export interface ChartData {
  categories: string[];
  series: { name: string; values: (number | null)[] }[];
}

const GROUPS = new Set(["barChart", "bar3DChart", "lineChart", "line3DChart", "pieChart", "pie3DChart", "doughnutChart", "areaChart", "area3DChart", "radarChart"]);

function strRef(p: string, f: string, values: string[]): string {
  const pts = values.map((v, i) => `<${p}:pt idx="${i}"><${p}:v>${escapeText(v)}</${p}:v></${p}:pt>`).join("");
  return `<${p}:strRef><${p}:f>${escapeText(f)}</${p}:f><${p}:strCache><${p}:ptCount val="${values.length}"/>${pts}</${p}:strCache></${p}:strRef>`;
}

function numRef(p: string, f: string, values: (number | null)[], format: string): string {
  const pts = values.map((v, i) => (v === null || !Number.isFinite(v) ? "" : `<${p}:pt idx="${i}"><${p}:v>${v}</${p}:v></${p}:pt>`)).join("");
  return `<${p}:numRef><${p}:f>${escapeText(f)}</${p}:f><${p}:numCache><${p}:formatCode>${escapeText(format)}</${p}:formatCode><${p}:ptCount val="${values.length}"/>${pts}</${p}:numCache></${p}:numRef>`;
}

/** Rewrites the chart part; returns the sheet name its formulas use. */
function rewriteChart(xml: string, data: ChartData): { xml: string; sheet: string } {
  const root = parseXml(xml);
  const groups = descendants(root, "plotArea").flatMap((pa) => pa.children.filter((c) => GROUPS.has(c.local)));
  if (!groups.length) {
    const kinds = descendants(root, "plotArea").flatMap((pa) => pa.children.map((c) => c.local)).filter((k) => k.endsWith("Chart"));
    throw new EditError(`This chart type (${kinds.join(", ") || "unknown"}) is not supported by update_chart; bar, column, line, area, pie, doughnut and radar charts are`);
  }
  const p = groups[0]!.name.split(":")[0]!;
  const sers = groups.flatMap((g) => kids(g, "ser").map((s) => ({ g, s })));
  if (!sers.length) throw new EditError("The chart has no series to update");
  const firstF = descendants(sers[0]!.s, "f")[0];
  const sheet = firstF ? (splitSheetRef(xml.slice(firstF.openEnd, firstF.closeStart)).sheet ?? "Sheet1") : "Sheet1";
  const qs = quoteSheet(sheet);
  const n = data.categories.length;
  const catF = `${qs}!$A$2:$A$${n + 1}`;
  const splices: Splice[] = [];
  const maxIdx = Math.max(...sers.map(({ s }) => Number(attr(xml, kid(s, "idx")!, "val") ?? 0)));
  const serXml = (s: XmlNode, i: number, fresh: boolean): string => {
    const col = numToCol(i + 2);
    const sx = parseXml(xml.slice(s.start, s.end));
    const text = xml.slice(s.start, s.end);
    const parts: Splice[] = [];
    const tx = kid(sx.children[0]!, "tx");
    const txXml = `<${p}:tx>${strRef(p, `${qs}!$${col}$1`, [data.series[i]!.name])}</${p}:tx>`;
    const cat = kid(sx.children[0]!, "cat");
    const val = kid(sx.children[0]!, "val");
    const format = (() => {
      const fc = val ? descendants(val, "formatCode")[0] : undefined;
      return fc ? text.slice(fc.openEnd, fc.closeStart) : "General";
    })();
    const catXml = `<${p}:cat>${strRef(p, catF, data.categories)}</${p}:cat>`;
    const valXml = `<${p}:val>${numRef(p, `${qs}!$${col}$2:$${col}$${n + 1}`, data.series[i]!.values.slice(0, n).concat(Array(Math.max(0, n - data.series[i]!.values.length)).fill(null)), format)}</${p}:val>`;
    if (tx) parts.push({ start: tx.start, end: tx.end, text: txXml });
    else {
      const order = kid(sx.children[0]!, "order")!;
      parts.push({ start: order.end, end: order.end, text: txXml });
    }
    if (cat) parts.push({ start: cat.start, end: cat.end, text: catXml });
    if (val) parts.push({ start: val.start, end: val.end, text: valXml });
    else throw new EditError("A chart series has no values (scatter and bubble charts are not supported)");
    if (!cat) parts.push({ start: val.start, end: val.start, text: catXml });
    if (fresh) {
      for (const k of ["idx", "order"]) {
        const node = kid(sx.children[0]!, k)!;
        parts.push({ start: node.start, end: node.end, text: withAttr(startTag(text, node), "val", String(maxIdx + 1 + (i - sers.length))) });
      }
      // A copied series gets the chart's automatic colour for its index.
      for (const k of ["spPr", "dPt", "marker"]) for (const node of kids(sx.children[0]!, k)) parts.push({ start: node.start, end: node.end, text: "" });
    }
    return applySplices(text, parts);
  };
  data.series.forEach((_, i) => {
    if (i < sers.length) {
      const { s } = sers[i]!;
      splices.push({ start: s.start, end: s.end, text: serXml(s, i, false) });
    } else {
      const { s } = sers[sers.length - 1]!;
      splices.push({ start: s.end, end: s.end, text: serXml(s, i, true) });
    }
  });
  for (const { s } of sers.slice(data.series.length)) splices.push({ start: s.start, end: s.end, text: "" });
  return { xml: applySplices(xml, splices), sheet };
}

/** Rewrites the embedded workbook's sheet: A2.. categories, row 1 series names, values below. */
function rewriteWorkbook(bytes: Uint8Array, sheetName: string, data: ChartData): Uint8Array {
  const pkg = new OfficePackage(bytes);
  const book = new Book(pkg);
  const sheet = book.sheet(sheetName) ?? book.sheets()[0];
  if (!sheet) return bytes;
  const xml = pkg.need(sheet.part);
  pkg.write(sheet.part, xml.replace(/<sheetData\b[^>]*\/>|<sheetData\b[^>]*>[\s\S]*?<\/sheetData>/, "<sheetData/>"));
  writeCell(book, sheet, { col: 1, row: 1 }, { value: " " });
  data.series.forEach((s, i) => writeCell(book, sheet, { col: i + 2, row: 1 }, { value: s.name }));
  data.categories.forEach((c, r) => {
    writeCell(book, sheet, { col: 1, row: r + 2 }, { value: c });
    data.series.forEach((s, i) => {
      const v = s.values[r];
      if (v !== null && v !== undefined) writeCell(book, sheet, { col: i + 2, row: r + 2 }, { value: v });
    });
  });
  const last = `${numToCol(data.series.length + 1)}${data.categories.length + 1}`;
  const sx = pkg.need(sheet.part);
  pkg.write(sheet.part, sx.replace(/<dimension ref="[^"]*"\/>/, `<dimension ref="A1:${last}"/>`));
  // A table over the data (PowerPoint makes one): its range and columns follow.
  for (const t of pkg.related(sheet.part, "table")) {
    let tx = pkg.need(t.name);
    tx = tx.replace(/(<table\b[^>]*\bref=")[^"]*"/, `$1A1:${last}"`).replace(/(<autoFilter\b[^>]*\bref=")[^"]*"/, `$1A1:${last}"`);
    const cols = [" ", ...data.series.map((s) => s.name)];
    const seen = new Set<string>();
    const unique = cols.map((c) => {
      let name = c;
      for (let k = 2; seen.has(name.toLowerCase()); k++) name = `${c}${k}`;
      seen.add(name.toLowerCase());
      return name;
    });
    tx = tx.replace(/<tableColumns\b[^>]*>[\s\S]*?<\/tableColumns>/, `<tableColumns count="${unique.length}">${unique.map((c, i) => `<tableColumn id="${i + 1}" name="${escapeText(c).replace(/"/g, "&quot;")}"/>`).join("")}</tableColumns>`);
    pkg.write(t.name, tx);
  }
  return pkg.save().bytes;
}

export function updateChart(pkg: OfficePackage, chartPart: string, data: ChartData): { series: number; categories: number; workbook: boolean } {
  for (const s of data.series) if (s.values.length > data.categories.length) throw new EditError(`Series "${s.name}" has ${s.values.length} values for ${data.categories.length} categories`);
  const { xml, sheet } = rewriteChart(pkg.need(chartPart), data);
  pkg.write(chartPart, xml);
  const embed = pkg.rels(chartPart).find((r) => r.type.endsWith("/package") && !r.external);
  let workbook = false;
  if (embed) {
    const part = OfficePackage.resolve(chartPart, embed.target);
    const bytes = pkg.bytes(part);
    if (bytes) {
      pkg.write(part, rewriteWorkbook(bytes, sheet, data));
      workbook = true;
    }
  }
  return { series: data.series.length, categories: data.categories.length, workbook };
}

export { descendants };

import { findOfficeTools, recalcWorkbook, type FormulaError, type OfficeTools } from "@vatsonai/office-render";
import { OfficePackage } from "../package";
import { formatRef, rangeCells, splitSheetRef } from "../refs";
import { applySplices, attr, decodeXml, descendants, escapeText, inner, kid, kids, parseXml, path, startTag, withAttr, type Splice } from "../xml";
import { Book } from "./book";

// Keeping cached values coherent after an edit: formula results come from a
// LibreOffice recalculation copied back into our own XML (only cells whose
// value changed are touched), and chart caches are rebuilt from the cells
// they point at. Without LibreOffice the workbook asks Excel to recalculate
// on open (fullCalcOnLoad).

export interface RecalcReport {
  by: "libreoffice" | null;
  /** Formula cells whose cached value changed. */
  updated: number;
  errors: FormulaError[];
  note?: string;
}

/** Formula cell values per sheet name, from a recalculated copy. */
function formulaValues(bytes: Uint8Array): Map<string, Map<string, { t: string; v: string }>> {
  const book = new Book(new OfficePackage(bytes));
  const out = new Map<string, Map<string, { t: string; v: string }>>();
  for (const s of book.sheets()) {
    const xml = book.pkg.need(s.part);
    const map = new Map<string, { t: string; v: string }>();
    const data = path(parseXml(xml), "worksheet", "sheetData");
    for (const row of data ? kids(data, "row") : [])
      for (const c of kids(row, "c")) {
        if (!kid(c, "f")) continue;
        const v = kid(c, "v");
        let t = attr(xml, c, "t") ?? "n";
        let value = v ? decodeXml(inner(xml, v)) : "";
        if (t === "s") {
          value = book.strings()[Number(value)] ?? "";
          t = "str";
        }
        map.set(attr(xml, c, "r") ?? "", { t, v: value });
      }
    out.set(s.name.toLowerCase(), map);
  }
  return out;
}

/** Writes changed formula results into the sheets; returns the count. */
function applyValues(book: Book, values: Map<string, Map<string, { t: string; v: string }>>): number {
  let updated = 0;
  for (const s of book.sheets()) {
    const fresh = values.get(s.name.toLowerCase());
    if (!fresh) continue;
    const xml = book.pkg.need(s.part);
    const data = path(parseXml(xml), "worksheet", "sheetData");
    const splices: Splice[] = [];
    for (const row of data ? kids(data, "row") : [])
      for (const c of kids(row, "c")) {
        const f = kid(c, "f");
        if (!f) continue;
        const want = fresh.get(attr(xml, c, "r") ?? "");
        if (!want) continue;
        const v = kid(c, "v");
        const t = attr(xml, c, "t") ?? "n";
        const have = v ? decodeXml(inner(xml, v)) : undefined;
        if (have === want.v && t === want.t) continue;
        if (have !== undefined && t === want.t && want.t === "n" && Number(have) === Number(want.v)) continue;
        const tag = withAttr(startTag(xml, c), "t", want.t === "n" ? undefined : want.t);
        const vName = f.name.replace(/f$/, "v");
        const body = `${xml.slice(f.start, f.end)}<${vName}>${escapeText(want.v)}</${vName}>`;
        const rest = v ? xml.slice(v.end, c.closeStart) : xml.slice(f.end, c.closeStart);
        splices.push({ start: c.start, end: c.end, text: `${tag}${body}${rest}</${c.name}>` });
        updated++;
      }
    if (splices.length) book.pkg.write(s.part, applySplices(xml, splices));
  }
  return updated;
}

/** Sets fullCalcOnLoad so Excel recalculates when it opens the file. */
export function markFullCalc(book: Book): void {
  const xml = book.workbookXml;
  const root = parseXml(xml);
  const wb = path(root, "workbook")!;
  const calc = kid(wb, "calcPr");
  if (calc) {
    if (attr(xml, calc, "fullCalcOnLoad") === "1") return;
    book.pkg.write(book.workbookPart, xml.slice(0, calc.start) + withAttr(startTag(xml, calc), "fullCalcOnLoad", "1") + xml.slice(calc.openEnd));
    return;
  }
  // calcPr sits after definedNames and before the elements that follow it.
  const later = wb.children.find((c) => ["oleSize", "customWorkbookViews", "pivotCaches", "smartTagPr", "smartTagTypes", "webPublishing", "fileRecoveryPr", "webPublishObjects", "extLst"].includes(c.local));
  const at = later ? later.start : wb.closeStart;
  const prefix = wb.name.includes(":") ? `${wb.name.split(":")[0]}:` : "";
  book.pkg.write(book.workbookPart, xml.slice(0, at) + `<${prefix}calcPr fullCalcOnLoad="1"/>` + xml.slice(at));
}

/** Removes calcChain.xml: Excel rebuilds it, and a stale one makes it repair the file. */
export function dropCalcChain(book: Book): void {
  const chain = book.pkg.related(book.workbookPart, "calcChain")[0];
  if (!chain) return;
  book.pkg.remove(chain.name);
  book.pkg.removeRel(book.workbookPart, chain.id);
  book.pkg.removeOverride(chain.name);
}

export async function recalc(book: Book, mode: "auto" | "never", tools?: OfficeTools | null): Promise<RecalcReport> {
  const found = mode === "never" ? null : tools === undefined ? findOfficeTools() : tools;
  if (!found) {
    markFullCalc(book);
    return { by: null, updated: 0, errors: [], note: mode === "never" ? "Formula results were not refreshed (recalc: never); Excel recalculates on open." : "LibreOffice is not installed here: formula results were not refreshed; Excel recalculates on open." };
  }
  const { bytes } = book.pkg.save();
  const result = await recalcWorkbook(bytes, { tools: found });
  const updated = applyValues(book, formulaValues(result.bytes));
  return { by: "libreoffice", updated, errors: result.errors };
}

/** Rebuilds chart caches from the cells they point at; returns the count of caches changed. */
export function refreshChartCaches(book: Book, touched: ReadonlySet<string>): number {
  const pkg = book.pkg;
  const charts = pkg.names.filter((n) => /^xl\/charts\/chart[^/]*\.xml$/.test(n));
  if (!charts.length) return 0;
  const cellText = new Map<string, Map<string, { text: string; numeric: boolean }>>();
  const cellsOf = (sheet: string) => {
    const key = sheet.toLowerCase();
    let m = cellText.get(key);
    if (!m) {
      m = new Map();
      const s = book.sheet(sheet);
      if (s) {
        const xml = pkg.need(s.part);
        const data = path(parseXml(xml), "worksheet", "sheetData");
        for (const row of data ? kids(data, "row") : [])
          for (const c of kids(row, "c")) {
            const r = book.readCell(xml, c);
            const t = attr(xml, c, "t") ?? "n";
            m.set(r.ref, { text: r.text, numeric: t === "n" && r.text !== "" && Number.isFinite(Number(r.text)) });
          }
      }
      cellText.set(key, m);
    }
    return m;
  };
  let changed = 0;
  for (const name of charts) {
    const xml = pkg.need(name);
    const root = parseXml(xml);
    const splices: Splice[] = [];
    for (const ref of [...descendants(root, "numRef"), ...descendants(root, "strRef")]) {
      const f = kid(ref, "f");
      const cache = kid(ref, ref.local === "numRef" ? "numCache" : "strCache");
      if (!f || !cache || cache.selfClosing) continue;
      const { sheet, range } = splitSheetRef(decodeXml(inner(xml, f)));
      if (!sheet || !book.sheet(sheet) || !touched.has(sheet.toLowerCase())) continue;
      const cells = cellsOf(sheet);
      const pos = rangeCells(range, 10_000);
      // Text caches over numbers or dates hold formatted text: leave them to Excel.
      if (ref.local === "strRef" && pos.some((at) => cells.get(formatRef(at))?.numeric)) continue;
      const p = cache.name.split(":")[0];
      const pts: string[] = [];
      pos.forEach((at, i) => {
        const c = cells.get(formatRef(at));
        if (!c || c.text === "") return;
        if (ref.local === "numRef" && !c.numeric) return;
        pts.push(`<${p}:pt idx="${i}"><${p}:v>${escapeText(c.text)}</${p}:v></${p}:pt>`);
      });
      const format = kid(cache, "formatCode");
      const head = format ? xml.slice(format.start, format.end) : "";
      const tail = kids(cache, "extLst").map((e) => xml.slice(e.start, e.end)).join("");
      const body = `${head}<${p}:ptCount val="${pos.length}"/>${pts.join("")}${tail}`;
      if (body !== inner(xml, cache)) {
        splices.push({ start: cache.openEnd, end: cache.closeStart, text: body });
        changed++;
      }
    }
    if (splices.length) pkg.write(name, applySplices(xml, splices));
  }
  return changed;
}

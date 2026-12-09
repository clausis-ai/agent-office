import { EditError } from "../errors";
import { OfficePackage } from "../package";
import { colToNum, numToCol, parseRef, rewriteFormula } from "../refs";
import { applySplices, attr, decodeXml, descendants, escapeText, inner, kid, kids, parseXml, path, startTag, withAttr, type Splice, type XmlNode } from "../xml";
import type { Book, SheetInfo } from "./book";

// Column widths and sheet deletes: the edits a model needs on a file it did
// not make, where it cannot rebuild the workbook from a spec.

/** Sets the width (in characters, as Excel shows it) of columns `from..to`, splitting `col` ranges that only partly overlap. */
export function setColumnWidth(book: Book, sheet: SheetInfo, columns: string, width: number): string {
  const m = /^\$?([A-Za-z]{1,3})(?::\$?([A-Za-z]{1,3}))?$/.exec(columns.trim());
  if (!m) throw new EditError(`"${columns}" is not a column or a column range, e.g. B or B:D`);
  const a = colToNum(m[1]!);
  const b = m[2] ? colToNum(m[2]) : a;
  const [from, to] = a <= b ? [a, b] : [b, a];
  if (to > 16_384) throw new EditError(`Column ${numToCol(to)} is past the last column (XFD)`);
  const xml = book.pkg.need(sheet.part);
  const root = parseXml(xml);
  const ws = path(root, "worksheet");
  if (!ws) throw new EditError(`Sheet "${sheet.name}" has no worksheet`);
  const prefix = ws.name.includes(":") ? `${ws.name.split(":")[0]}:` : "";
  const cols = kid(ws, "cols");
  const w = String(Math.round(width * 100) / 100);
  // Existing ranges as [min, max, attributes without min/max], split around the new range.
  const items: { min: number; max: number; tag: string }[] = [];
  for (const c of cols ? kids(cols, "col") : []) {
    const min = Number(attr(xml, c, "min"));
    const max = Number(attr(xml, c, "max"));
    const tag = startTag(xml, c);
    if (max < from || min > to) {
      items.push({ min, max, tag });
      continue;
    }
    if (min < from) items.push({ min, max: from - 1, tag });
    if (max > to) items.push({ min: to + 1, max, tag });
    // The overlapping part keeps its other attributes (style, hidden) with the new width.
    for (let s = Math.max(min, from); s <= Math.min(max, to); ) {
      const e = Math.min(max, to);
      items.push({ min: s, max: e, tag: withAttr(withAttr(tag, "width", w), "customWidth", "1") });
      s = e + 1;
    }
  }
  // Columns the old ranges did not cover.
  const covered = (c: number) => items.some((it) => it.min <= c && it.max >= c);
  for (let c = from; c <= to; c++) {
    if (covered(c)) continue;
    let e = c;
    while (e + 1 <= to && !covered(e + 1)) e++;
    items.push({ min: c, max: e, tag: `<${prefix}col min="${c}" max="${e}" width="${w}" customWidth="1"/>` });
    c = e;
  }
  items.sort((x, y) => x.min - y.min);
  const body = items
    .map((it) => {
      let tag = withAttr(withAttr(it.tag, "min", String(it.min)), "max", String(it.max));
      if (!tag.endsWith("/>")) tag = tag.replace(/>$/, "/>");
      return tag;
    })
    .join("");
  const text = `<${prefix}cols>${body}</${prefix}cols>`;
  let next: string;
  if (cols) next = xml.slice(0, cols.start) + text + xml.slice(cols.end);
  else {
    // cols goes after sheetFormatPr (or sheetViews, sheetPr, dimension) and before sheetData.
    const before = ["sheetFormatPr", "sheetViews", "dimension", "sheetPr"].map((n) => kid(ws, n)).find((n): n is XmlNode => !!n);
    const data = kid(ws, "sheetData");
    const at = before ? before.end : data ? data.start : ws.openEnd;
    next = xml.slice(0, at) + text + xml.slice(at);
  }
  book.pkg.write(sheet.part, next);
  return `'${sheet.name}': column${from === to ? "" : "s"} ${numToCol(from)}${from === to ? "" : `:${numToCol(to)}`} width ${w}`;
}

const FORMULA_ELEMENTS = new Set(["f", "formula", "formula1", "formula2"]);

/** Points every reference to `sheet` in a part's formulas at #REF!; returns how many formulas changed. */
function breakRefs(pkg: OfficePackage, part: string, sheet: string, home?: string): number {
  const xml = pkg.text(part);
  if (!xml) return 0;
  const lower = sheet.toLowerCase();
  const root = parseXml(xml);
  const splices: Splice[] = [];
  const walk = (n: XmlNode) => {
    for (const c of n.children) {
      if (FORMULA_ELEMENTS.has(c.local) && !c.selfClosing) {
        const text = decodeXml(inner(xml, c));
        const next = rewriteFormula(text, ({ sheet: s, range }) => ((s ?? home)?.toLowerCase() === lower ? { range: null } : { range }));
        if (next !== text) splices.push({ start: c.openEnd, end: c.closeStart, text: escapeText(next) });
        continue;
      }
      walk(c);
    }
  };
  walk(root);
  if (splices.length) pkg.write(part, applySplices(xml, splices));
  return splices.length;
}

/** Parts any relationship in the package still points at. */
function referenced(pkg: OfficePackage): Set<string> {
  const out = new Set<string>();
  for (const name of pkg.names) {
    if (!name.endsWith(".rels")) continue;
    const owner = name === "_rels/.rels" ? "" : name.replace(/_rels\/([^/]+)\.rels$/, "$1");
    for (const r of pkg.rels(owner)) if (!r.external) out.add(OfficePackage.resolve(owner, r.target));
  }
  return out;
}

/** Deletes a sheet with the parts only it used; formulas elsewhere that read it become #REF!. */
export function deleteSheet(book: Book, sheet: SheetInfo): { summary: string; warnings: string[] } {
  const pkg = book.pkg;
  const sheets = book.sheets();
  const index = sheets.findIndex((s) => s.part === sheet.part);
  if (sheets.filter((s) => !s.hidden && s.part !== sheet.part).length === 0) throw new EditError("A workbook needs at least one visible sheet; this is the last one");
  const warnings: string[] = [];

  // Formulas on the other sheets, in charts and in names that read the sheet.
  let broken = 0;
  for (const s of sheets) if (s.part !== sheet.part) broken += breakRefs(pkg, s.part, sheet.name, s.name);
  const charts = pkg.names.filter((n) => /^xl\/charts\/chart[^/]*\.xml$/.test(n));

  // The workbook: the sheet entry, names on or into it, the active tab.
  let wb = book.workbookXml;
  const root = parseXml(wb);
  const splices: Splice[] = [];
  const entry = descendants(root, "sheet").find((n) => attr(wb, n, "r:id") === sheet.rid)!;
  splices.push({ start: entry.start, end: entry.end, text: "" });
  const lower = sheet.name.toLowerCase();
  const droppedNames: string[] = [];
  for (const n of descendants(root, "definedName")) {
    const local = attr(wb, n, "localSheetId");
    const name = attr(wb, n, "name") ?? "";
    let readsSheet = false;
    rewriteFormula(decodeXml(inner(wb, n)), ({ sheet: s, range }) => {
      if (s?.toLowerCase() === lower) readsSheet = true;
      return { range };
    });
    if (local === String(index) || readsSheet) {
      splices.push({ start: n.start, end: n.end, text: "" });
      if (!name.startsWith("_xlnm.")) droppedNames.push(name);
    } else if (local !== undefined && Number(local) > index) splices.push({ start: n.start, end: n.openEnd, text: withAttr(startTag(wb, n), "localSheetId", String(Number(local) - 1)) });
  }
  const view = descendants(root, "workbookView")[0];
  if (view) {
    let tag = startTag(wb, view);
    for (const a of ["activeTab", "firstSheet"]) {
      const v = attr(wb, view, a);
      if (v === undefined) continue;
      const nv = Number(v) > index ? Number(v) - 1 : Number(v) === index ? Math.max(0, Math.min(index, sheets.length - 2)) : Number(v);
      tag = withAttr(tag, a, String(nv));
    }
    splices.push({ start: view.start, end: view.openEnd, text: tag });
  }
  wb = applySplices(wb, splices);
  // An empty definedNames element is not allowed.
  wb = wb.replace(/<((?:\w+:)?definedNames)>\s*<\/\1>/, "");
  pkg.write(book.workbookPart, wb);
  if (droppedNames.length) warnings.push(`Names that pointed at sheet '${sheet.name}' were removed: ${droppedNames.join(", ")}`);
  pkg.removeRel(book.workbookPart, sheet.rid);

  // The sheet part and what only it used (tables, drawings, charts, comments).
  const drop = (part: string) => {
    const children = pkg.rels(part).filter((r) => !r.external).map((r) => OfficePackage.resolve(part, r.target));
    pkg.remove(part);
    pkg.remove(OfficePackage.relsName(part));
    pkg.removeOverride(part);
    const still = referenced(pkg);
    for (const c of children) if (pkg.has(c) && !still.has(c) && !/styles|theme|sharedStrings|printerSettings/.test(c)) drop(c);
  };
  drop(sheet.part);
  for (const name of charts) if (pkg.has(name)) broken += breakRefs(pkg, name, sheet.name);
  // Defined-name formulas and data validations that read it are handled; pivot caches keep their copy of the data.
  if (broken) warnings.push(`${broken} formula${broken === 1 ? "" : "s"} on other sheets or in charts read sheet '${sheet.name}' and now show #REF!`);

  const app = pkg.text("docProps/app.xml");
  if (app) {
    const esc = escapeText(sheet.name).replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    const next = app.replace(new RegExp(`<vt:lpstr>${esc}</vt:lpstr>`), "").replace(/(<vt:vector size=")(\d+)(" baseType="lpstr">)/, (_a, x: string, n: string, y: string) => `${x}${Math.max(0, Number(n) - 1)}${y}`).replace(/(<vt:lpstr>Worksheets<\/vt:lpstr><\/vt:variant><vt:variant><vt:i4>)(\d+)/, (_a, x: string, n: string) => `${x}${Math.max(0, Number(n) - 1)}`);
    if (next !== app) pkg.write("docProps/app.xml", next);
  }
  return { summary: `deleted sheet '${sheet.name}'`, warnings };
}

/** Top-left cell of a range write. */
export function topLeft(ref: string): { col: number; row: number } {
  const p = parseRef(ref.replace(/\$/g, ""));
  if (!p) throw new EditError(`"${ref}" is not a cell reference, e.g. B4`);
  return p;
}

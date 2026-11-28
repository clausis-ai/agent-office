import { compileWorkbook } from "@vatsonai/office-compile";
import { parseWorkbookSpec, type SheetSpec } from "@vatsonai/office-spec";
import { EditError, nearest } from "../errors";
import { copyTree, OfficePackage } from "../package";
import { renameInFormula } from "../refs";
import { applySplices, attr, decodeXml, descendants, escapeAttr, escapeText, inner, kid, kids, outer, parseXml, path, startTag, withAttr, type Splice, type XmlNode } from "../xml";
import { Book, NS, type SheetInfo } from "./book";
import { Styles, stylesPart } from "./styles";

// Sheet-level ops: rename (every ref follows) and add a sheet compiled from a
// WorkbookSpec sheet, moved into this workbook with its styles, strings,
// tables, charts and comments.

const BAD_NAME = /[[\]:*?/\\]/;

export function checkSheetName(book: Book, name: string, except?: string): void {
  if (BAD_NAME.test(name) || name.startsWith("'") || name.endsWith("'") || name.length > 31 || !name.trim()) {
    throw new EditError(`"${name}" is not a valid sheet name: at most 31 characters, none of [ ] : * ? / \\, no quote at either end`);
  }
  const clash = book.sheets().find((s) => s.name.toLowerCase() === name.toLowerCase() && s.name !== except);
  if (clash) throw new EditError(`A sheet named "${clash.name}" already exists`);
}

const FORMULA_ELEMENTS = new Set(["f", "formula", "formula1", "formula2", "definedName", "calculatedColumnFormula", "totalsRowFormula"]);

/** Renames in every formula-like element of a part; returns the count changed. */
function renameInPart(pkg: OfficePackage, part: string, from: string, to: string): number {
  const xml = pkg.text(part);
  if (!xml) return 0;
  const root = parseXml(xml);
  const splices: Splice[] = [];
  const walk = (n: XmlNode) => {
    for (const c of n.children) {
      if (FORMULA_ELEMENTS.has(c.local) && !c.selfClosing) {
        const text = decodeXml(inner(xml, c));
        const next = renameInFormula(text, from, to);
        if (next !== text) splices.push({ start: c.openEnd, end: c.closeStart, text: escapeText(next) });
        continue;
      }
      // Hyperlink locations inside the workbook: 'Sheet'!A1.
      const loc = c.local === "hyperlink" ? attr(xml, c, "location") : undefined;
      if (loc !== undefined) {
        const next = renameInFormula(loc, from, to);
        if (next !== loc) splices.push({ start: c.start, end: c.openEnd, text: withAttr(startTag(xml, c), "location", next) });
      }
      walk(c);
    }
  };
  walk(root);
  if (splices.length) pkg.write(part, applySplices(xml, splices));
  return splices.length;
}

export function renameSheet(book: Book, sheet: SheetInfo, to: string): number {
  checkSheetName(book, to, sheet.name);
  const pkg = book.pkg;
  const from = sheet.name;
  const wb = book.workbookXml;
  const root = parseXml(wb);
  const node = descendants(root, "sheet").find((n) => attr(wb, n, "name") === from)!;
  pkg.write(book.workbookPart, wb.slice(0, node.start) + withAttr(startTag(wb, node), "name", to) + wb.slice(node.openEnd));
  let n = renameInPart(pkg, book.workbookPart, from, to);
  for (const s of book.sheets()) n += renameInPart(pkg, s.part, from, to);
  for (const name of pkg.names) {
    if (/^xl\/(charts\/chart[^/]*|tables\/table[^/]*)\.xml$/.test(name)) n += renameInPart(pkg, name, from, to);
    if (/^xl\/pivotCache\/pivotCacheDefinition[^/]*\.xml$/.test(name)) {
      const xml = pkg.need(name);
      const next = xml.replace(/(<(?:\w+:)?worksheetSource\b[^>]*\bsheet=")([^"]*)(")/g, (all, a: string, s: string, b: string) => (decodeXml(s).toLowerCase() === from.toLowerCase() ? `${a}${escapeAttr(to)}${b}` : all));
      if (next !== xml) pkg.write(name, next);
    }
  }
  const app = pkg.text("docProps/app.xml");
  if (app) {
    const next = app.replace(new RegExp(`<vt:lpstr>${escapeText(from).replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}</vt:lpstr>`), `<vt:lpstr>${escapeText(to)}</vt:lpstr>`);
    if (next !== app) pkg.write("docProps/app.xml", next);
  }
  return n;
}

// Add a sheet ------------------------------------------------------------------

/** Compiles the sheet alone (other sheets as empty stand-ins, so cross-sheet formulas parse). */
async function compileSheet(book: Book, sheet: SheetSpec): Promise<Uint8Array> {
  const stubs = book.sheets().map((s) => ({ name: s.name, cells: [] }));
  const parsed = parseWorkbookSpec({ sheets: [...stubs, sheet] });
  if (!parsed.ok) {
    const issues = parsed.issues.filter((i) => i.severity === "error").map((i) => `${i.path}: ${i.message}`);
    throw new EditError(`The new sheet spec has errors: ${issues.slice(0, 5).join("; ")}`);
  }
  return compileWorkbook(parsed.spec);
}

/** Maps style indices of the compiled workbook into this one. */
class StyleMap {
  private readonly xfs = new Map<number, number>();
  private readonly dxfs = new Map<number, number>();
  constructor(
    private readonly src: { xml: string; root: XmlNode },
    private readonly dst: Styles,
  ) {}

  private items(name: string): string[] {
    const n = path(this.src.root, "styleSheet", name);
    return n ? n.children.map((c) => outer(this.src.xml, c)) : [];
  }

  xf(i: number): number {
    const hit = this.xfs.get(i);
    if (hit !== undefined) return hit;
    let xf = this.items("cellXfs")[i] ?? this.items("cellXfs")[0]!;
    const get = (a: string) => Number(new RegExp(`\\b${a}="(\\d+)"`).exec(xf)?.[1] ?? 0);
    const set = (a: string, v: number) => {
      xf = new RegExp(`\\b${a}="`).test(xf) ? xf.replace(new RegExp(`\\b${a}="\\d+"`), `${a}="${v}"`) : xf;
    };
    const numFmt = get("numFmtId");
    if (numFmt >= 164) {
      const code = this.items("numFmts").map((it) => [Number(/numFmtId="(\d+)"/.exec(it)?.[1]), /formatCode="([^"]*)"/.exec(it)?.[1]] as const).find(([id]) => id === numFmt)?.[1];
      if (code !== undefined) set("numFmtId", this.dst.numFmtId(decodeXml(code)));
    }
    set("fontId", this.dst.append("fonts", this.items("fonts")[get("fontId")] ?? "<font/>", ["fills", "borders", "cellStyleXfs", "cellXfs"]));
    set("fillId", this.dst.append("fills", this.items("fills")[get("fillId")] ?? '<fill><patternFill patternType="none"/></fill>', ["borders", "cellStyleXfs", "cellXfs"]));
    set("borderId", this.dst.append("borders", this.items("borders")[get("borderId")] ?? "<border/>", ["cellStyleXfs", "cellXfs"]));
    set("xfId", 0);
    const out = this.dst.append("cellXfs", xf, ["cellStyles", "dxfs", "tableStyles", "colors", "extLst"]);
    this.xfs.set(i, out);
    return out;
  }

  dxf(i: number): number {
    const hit = this.dxfs.get(i);
    if (hit !== undefined) return hit;
    const out = this.dst.append("dxfs", this.items("dxfs")[i] ?? "<dxf/>", ["tableStyles", "colors", "extLst"]);
    this.dxfs.set(i, out);
    return out;
  }
}

export async function addSheet(book: Book, spec: SheetSpec, position: number | undefined): Promise<string> {
  checkSheetName(book, spec.name);
  const pkg = book.pkg;
  const compiled = new OfficePackage(await compileSheet(book, spec));
  const srcBook = new Book(compiled);
  const srcSheet = srcBook.sheet(spec.name)!;
  const srcStylesPart = stylesPart(compiled, srcBook.workbookPart);
  const dstStylesPart = stylesPart(pkg, book.workbookPart);
  if (!srcStylesPart || !dstStylesPart) throw new EditError("The workbook has no styles part");
  const srcStylesXml = compiled.need(srcStylesPart);
  const map = new StyleMap({ xml: srcStylesXml, root: parseXml(srcStylesXml) }, new Styles(pkg, dstStylesPart));
  const strings = srcBook.strings();

  // The sheet XML with styles and strings mapped.
  const xml = compiled.need(srcSheet.part);
  const root = parseXml(xml);
  const splices: Splice[] = [];
  const ws = path(root, "worksheet")!;
  for (const n of descendants(ws, "c")) {
    let tag = startTag(xml, n);
    const s = attr(xml, n, "s");
    if (s !== undefined) tag = withAttr(tag, "s", String(map.xf(Number(s))));
    splices.push({ start: n.start, end: n.openEnd, text: tag });
    const v = kid(n, "v");
    if (attr(xml, n, "t") === "s" && v) splices.push({ start: v.openEnd, end: v.closeStart, text: String(book.addString(strings[Number(inner(xml, v))] ?? "")) });
  }
  for (const n of [...descendants(ws, "row"), ...descendants(ws, "col")]) {
    const a = n.local === "row" ? "s" : "style";
    const s = attr(xml, n, a);
    if (s !== undefined) splices.push({ start: n.start, end: n.openEnd, text: withAttr(startTag(xml, n), a, String(map.xf(Number(s)))) });
  }
  for (const n of descendants(ws, "cfRule")) {
    const d = attr(xml, n, "dxfId");
    if (d !== undefined) splices.push({ start: n.start, end: n.openEnd, text: withAttr(startTag(xml, n), "dxfId", String(map.dxf(Number(d)))) });
  }
  for (const n of descendants(ws, "sheetView")) if (attr(xml, n, "tabSelected") !== undefined) splices.push({ start: n.start, end: n.openEnd, text: withAttr(startTag(xml, n), "tabSelected", undefined) });
  const sheetXml = applySplices(xml, splices);

  // Parts the sheet links to, then the sheet itself.
  const done = new Map<string, string>();
  const tableIds = new Set(pkg.names.filter((n) => /^xl\/tables\/[^/]+\.xml$/.test(n)).map((n) => Number(/<(?:\w+:)?table\b[^>]*\bid="(\d+)"/.exec(pkg.need(n))?.[1] ?? 0)));
  const tableNames = new Set(
    pkg.names.filter((n) => /^xl\/tables\/[^/]+\.xml$/.test(n)).map((n) => (/<(?:\w+:)?table\b[^>]*\bdisplayName="([^"]+)"/.exec(pkg.need(n))?.[1] ?? "").toLowerCase()),
  );
  const fix = (name: string, text: string) => {
    if (!/^xl\/tables\//.test(name)) return text;
    const id = Math.max(0, ...tableIds) + 1;
    tableIds.add(id);
    let out = text.replace(/(<(?:\w+:)?table\b[^>]*\bid=")(\d+)(")/, `$1${id}$3`);
    const display = /<(?:\w+:)?table\b[^>]*\bdisplayName="([^"]+)"/.exec(out)?.[1];
    if (display && tableNames.has(display.toLowerCase())) {
      let n = 2;
      while (tableNames.has(`${display}_${n}`.toLowerCase())) n++;
      out = out.replace(/(\b(?:name|displayName)=")([^"]+)(")/g, `$1${display}_${n}$3`);
      tableNames.add(`${display}_${n}`.toLowerCase());
    }
    for (const d of ["headerRowDxfId", "dataDxfId", "totalsRowDxfId"]) out = out.replace(new RegExp(`\\b${d}="(\\d+)"`, "g"), (_a, v: string) => `${d}="${map.dxf(Number(v))}"`);
    return out;
  };
  const sheetPart = pkg.freeName("xl/worksheets/sheet#.xml");
  done.set(srcSheet.part, sheetPart);
  pkg.write(sheetPart, sheetXml);
  pkg.addOverride(sheetPart, "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml");
  const rels = compiled.rels(srcSheet.part);
  if (rels.length) {
    const lines = rels.map((r) => {
      const target = r.external ? r.target : OfficePackage.relative(sheetPart, copyTree(compiled, pkg, OfficePackage.resolve(srcSheet.part, r.target), done, fix));
      return `<Relationship Id="${escapeAttr(r.id)}" Type="${escapeAttr(r.type)}" Target="${escapeAttr(target)}"${r.external ? ' TargetMode="External"' : ""}/>`;
    });
    pkg.write(OfficePackage.relsName(sheetPart), `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${lines.join("")}</Relationships>`);
  }

  // The workbook: the sheet entry at its position, local names moved along.
  const rid = pkg.addRel(book.workbookPart, NS.worksheet, OfficePackage.relative(book.workbookPart, sheetPart));
  let wb = book.workbookXml;
  let wroot = parseXml(wb);
  const sheetsNode = descendants(wroot, "sheets")[0]!;
  const list = kids(sheetsNode, "sheet");
  const index = Math.min(Math.max(1, position ?? list.length + 1), list.length + 1) - 1;
  const id = Math.max(0, ...list.map((n) => Number(attr(wb, n, "sheetId") ?? 0))) + 1;
  const prefix = sheetsNode.name.includes(":") ? `${sheetsNode.name.split(":")[0]}:` : "";
  const entry = `<${prefix}sheet name="${escapeAttr(spec.name)}" sheetId="${id}" r:id="${rid}"/>`;
  const at = index < list.length ? list[index]!.start : sheetsNode.closeStart;
  const ws2: Splice[] = [{ start: at, end: at, text: entry }];
  for (const n of descendants(wroot, "definedName")) {
    const local = attr(wb, n, "localSheetId");
    if (local !== undefined && Number(local) >= index) ws2.push({ start: n.start, end: n.openEnd, text: withAttr(startTag(wb, n), "localSheetId", String(Number(local) + 1)) });
  }
  const view = descendants(wroot, "workbookView")[0];
  const active = view ? attr(wb, view, "activeTab") : undefined;
  if (view && active !== undefined && Number(active) >= index) ws2.push({ start: view.start, end: view.openEnd, text: withAttr(startTag(wb, view), "activeTab", String(Number(active) + 1)) });
  wb = applySplices(wb, ws2);
  // Sheet-local names of the compiled sheet (print titles and the like).
  const srcWb = srcBook.workbookXml;
  const srcIndex = srcBook.sheets().findIndex((s) => s.name === spec.name);
  const names = descendants(parseXml(srcWb), "definedName").filter((n) => attr(srcWb, n, "localSheetId") === String(srcIndex));
  if (names.length) {
    wroot = parseXml(wb);
    const dn = descendants(wroot, "definedNames")[0];
    const items = names.map((n) => withAttr(startTag(srcWb, n), "localSheetId", String(index)) + inner(srcWb, n) + `</${n.name}>`).join("");
    if (dn) wb = wb.slice(0, dn.closeStart) + items + wb.slice(dn.closeStart);
    else {
      const sheetsEnd = descendants(wroot, "sheets")[0]!.end;
      wb = wb.slice(0, sheetsEnd) + `<${prefix}definedNames>${items}</${prefix}definedNames>` + wb.slice(sheetsEnd);
    }
  }
  pkg.write(book.workbookPart, wb);
  return sheetPart;
}

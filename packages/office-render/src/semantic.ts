import { decodeXml, relsSourcePart } from "./xml";

// Semantic checks of an OOXML package: the cross-part rules a schema cannot
// express and that Office enforces on open (by refusing the file or by offering
// to repair it). They run on the parts' text, so they stay fast on large files.

export type SemanticIssueCode =
  | "duplicate_relationship_id"
  | "missing_relationship"
  | "wrong_content_type"
  | "duplicate_content_type"
  | "bad_sheet_name"
  | "duplicate_sheet_id"
  | "bad_defined_name"
  | "bad_cell_ref"
  | "bad_shared_string_ref"
  | "shared_string_count"
  | "bad_style_ref"
  | "overlapping_merge"
  | "bad_chart_ref"
  | "bad_chart_axis"
  | "bad_numbering_ref"
  | "missing_style"
  | "duplicate_drawing_id"
  | "duplicate_bookmark_id"
  | "bad_slide_id";

export interface SemanticIssue {
  code: SemanticIssueCode;
  severity: "error" | "warning";
  part?: string;
  detail: string;
}

const REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

const MAIN_TYPES: Record<string, RegExp> = {
  "word/document.xml": /^application\/vnd\.(?:openxmlformats-officedocument\.wordprocessingml\.(?:document|template)\.main\+xml|ms-word\.(?:document|template)\.macroEnabled(?:Template)?\.main\+xml)$/,
  "xl/workbook.xml": /^application\/vnd\.(?:openxmlformats-officedocument\.spreadsheetml\.(?:sheet|template)\.main\+xml|ms-excel\.(?:sheet|template)\.macroEnabled\.main\+xml)$/,
  "ppt/presentation.xml": /^application\/vnd\.(?:openxmlformats-officedocument\.presentationml\.(?:presentation|template|slideshow)\.main\+xml|ms-powerpoint\.(?:presentation|template|slideshow)\.macroEnabled\.main\+xml)$/,
};

function attrOf(tag: string, name: string): string | undefined {
  const m = new RegExp(`\\s${name.replace(":", "\\:")}\\s*=\\s*"([^"]*)"`).exec(tag);
  return m ? decodeXml(m[1]!) : undefined;
}

function tags(xml: string, qname: string): string[] {
  return [...xml.matchAll(new RegExp(`<${qname.replace(":", "\\:")}(?=[\\s/>])[^>]*>`, "g"))].map((m) => m[0]);
}

/** The prefixes a part binds to a namespace (usually just "r" for relationships). */
function prefixesFor(xml: string, uri: string): string[] {
  const out = new Set<string>();
  for (const m of xml.matchAll(/\sxmlns:([\w.-]+)="([^"]*)"/g)) if (m[2] === uri) out.add(m[1]!);
  return [...out];
}

function dupes<T>(values: readonly T[]): T[] {
  const seen = new Set<T>();
  const out = new Set<T>();
  for (const v of values) (seen.has(v) ? out : seen).add(v);
  return [...out];
}

/** "AB12" -> [col 28, row 12]; null when it is not a plain A1 reference within the sheet grid. */
export function parseCellRef(ref: string): [number, number] | null {
  const m = /^\$?([A-Z]{1,3})\$?(\d{1,7})$/.exec(ref);
  if (!m) return null;
  let col = 0;
  for (const ch of m[1]!) col = col * 26 + (ch.charCodeAt(0) - 64);
  const row = Number(m[2]);
  if (col < 1 || col > 16384 || row < 1 || row > 1048576) return null;
  return [col, row];
}

/** A sheet name Excel accepts: 1 to 31 characters, none of []:*?/\, not starting or ending with an apostrophe. */
export function sheetNameProblem(name: string): string | null {
  if (name.length === 0) return "is empty";
  if ([...name].length > 31) return "is longer than 31 characters";
  if (/[[\]:*?/\\]/.test(name)) return "contains one of [ ] : * ? / \\";
  if (name.startsWith("'") || name.endsWith("'")) return "starts or ends with an apostrophe";
  if (name.toLowerCase() === "history") return 'is the reserved name "History"';
  return null;
}

/** Sheet names a formula or chart reference points at: 'My sheet'!A1 or Sheet1!A1. */
function referencedSheets(formula: string): string[] {
  const out: string[] = [];
  for (const m of formula.matchAll(/'((?:[^']|'')+)'!|(?<![\w.'])([^\s'!(),;:+\-*/^&=<>"{}[\]]+)!/g)) {
    out.push(m[1] !== undefined ? m[1].replace(/''/g, "'") : m[2]!);
  }
  return out;
}

export function semanticIssues(kind: "docx" | "xlsx" | "pptx" | null, text: ReadonlyMap<string, string>, parts: ReadonlySet<string>): SemanticIssue[] {
  const issues: SemanticIssue[] = [];
  const add = (code: SemanticIssueCode, severity: "error" | "warning", part: string | undefined, detail: string) =>
    issues.push({ code, severity, part, detail });

  // Relationships: unique ids per rels part, and every r:id a part uses exists in its rels.
  const relIds = new Map<string, Map<string, string>>();
  for (const [p, xml] of text) {
    if (!p.endsWith(".rels")) continue;
    const ids = tags(xml, "Relationship").map((t) => [attrOf(t, "Id") ?? "", attrOf(t, "Type") ?? ""] as const);
    for (const d of dupes(ids.map(([id]) => id))) add("duplicate_relationship_id", "error", p, `relationship id ${d} is used twice`);
    relIds.set(relsSourcePart(p), new Map(ids));
  }
  for (const [p, xml] of text) {
    if (p.endsWith(".rels") || p === "[Content_Types].xml") continue;
    const prefixes = prefixesFor(xml, REL_NS);
    if (!prefixes.length) continue;
    const known = relIds.get(p) ?? new Map<string, string>();
    const re = new RegExp(`\\s(?:${prefixes.join("|")}):(id|embed|link|pict|dm|lo|qs|cs|href)="([^"]*)"`, "g");
    const missing = new Set<string>();
    for (const m of xml.matchAll(re)) if (m[2] && !known.has(m[2])) missing.add(`${m[1]}=${m[2]}`);
    for (const m of missing) add("missing_relationship", "error", p, `r:${m} has no relationship in the part's rels`);
  }

  // Content types: the main part has the right type, no extension or part is declared twice.
  const ct = text.get("[Content_Types].xml");
  if (ct) {
    const overrides = tags(ct, "Override").map((t) => [decodeURI(attrOf(t, "PartName") ?? "").replace(/^\//, ""), attrOf(t, "ContentType") ?? ""] as const);
    const defaults = tags(ct, "Default").map((t) => (attrOf(t, "Extension") ?? "").toLowerCase());
    for (const d of dupes(overrides.map(([p]) => p.toLowerCase()))) add("duplicate_content_type", "error", "[Content_Types].xml", `part /${d} has two overrides`);
    for (const d of dupes(defaults)) add("duplicate_content_type", "error", "[Content_Types].xml", `extension ${d} has two defaults`);
    for (const [main, re] of Object.entries(MAIN_TYPES)) {
      if (!parts.has(main)) continue;
      const type = overrides.find(([p]) => p === main)?.[1] ?? tags(ct, "Default").find((t) => (attrOf(t, "Extension") ?? "").toLowerCase() === "xml")?.match(/ContentType="([^"]*)"/)?.[1];
      if (!type || !re.test(type)) add("wrong_content_type", "error", main, `content type ${type ?? "(none)"} is not a main document type`);
    }
  }

  // Charts, in any kind of package: every axis a chart group names exists, and every axis is used.
  for (const [p, xml] of text) {
    if (!/\/charts\/chart\d+\.xml$/.test(p)) continue;
    const plot = /<c:plotArea\b[\s\S]*<\/c:plotArea>/.exec(xml)?.[0] ?? "";
    const axes = new Set<string>();
    for (const m of plot.matchAll(/<c:(?:catAx|valAx|dateAx|serAx)>[\s\S]*?<c:axId val="(\d+)"/g)) axes.add(m[1]!);
    for (const m of plot.matchAll(/<c:(\w+Chart)>([\s\S]*?)<\/c:\1>/g)) {
      const ids = [...m[2]!.matchAll(/<c:axId val="(\d+)"\s*\/>/g)].map((a) => a[1]!);
      const is3d = /3DChart$|^surfaceChart$/.test(m[1]!);
      const want = /^(pie|doughnut|ofPie|pie3D)Chart$/.test(m[1]!) ? 0 : is3d ? -1 : 2;
      if (want >= 0 && ids.length !== want) add("bad_chart_axis", "error", p, `${m[1]} names ${ids.length} axes; it takes ${want}`);
      for (const id of ids) if (!axes.has(id)) add("bad_chart_axis", "error", p, `${m[1]} names axis ${id}, which the chart does not define`);
    }
    for (const m of xml.matchAll(/<c:(?:numCache|strCache)>([\s\S]*?)<\/c:(?:numCache|strCache)>/g)) {
      const count = Number(/<c:ptCount val="(\d+)"/.exec(m[1]!)?.[1] ?? "0");
      for (const pt of m[1]!.matchAll(/<c:pt idx="(\d+)"/g)) {
        if (Number(pt[1]) >= count) {
          add("bad_chart_ref", "error", p, `cached point ${pt[1]} is outside ptCount ${count}`);
          break;
        }
      }
    }
  }

  if (kind === "xlsx") xlsxIssues(text, add);
  if (kind === "docx") docxIssues(text, add);
  if (kind === "pptx") pptxIssues(text, add);
  return issues;
}

type Add = (code: SemanticIssueCode, severity: "error" | "warning", part: string | undefined, detail: string) => void;

function xlsxIssues(text: ReadonlyMap<string, string>, add: Add): void {
  const wb = text.get("xl/workbook.xml");
  if (!wb) return;
  const sheets = tags(wb, "sheet").map((t) => ({ name: attrOf(t, "name") ?? "", id: attrOf(t, "sheetId") ?? "" }));
  for (const s of sheets) {
    const problem = sheetNameProblem(s.name);
    // Excel's UI reserves "History", but Excel opens a file with such a sheet without complaint.
    if (problem) add("bad_sheet_name", /reserved/.test(problem) ? "warning" : "error", "xl/workbook.xml", `sheet name "${s.name}" ${problem}`);
  }
  for (const d of dupes(sheets.map((s) => s.name.toLowerCase()))) add("bad_sheet_name", "error", "xl/workbook.xml", `sheet name "${d}" is used twice (names are case-insensitive)`);
  for (const d of dupes(sheets.map((s) => s.id))) add("duplicate_sheet_id", "error", "xl/workbook.xml", `sheetId ${d} is used twice`);
  const sheetNames = new Set(sheets.map((s) => s.name.toLowerCase()));

  const names = [...wb.matchAll(/<definedName\b([^>]*)>([\s\S]*?)<\/definedName>/g)].map((m) => ({
    name: attrOf(m[0], "name") ?? "",
    scope: attrOf(m[0], "localSheetId"),
    formula: decodeXml(m[2]!),
  }));
  for (const n of names) {
    if (n.scope !== undefined && !(Number(n.scope) >= 0 && Number(n.scope) < sheets.length)) add("bad_defined_name", "error", "xl/workbook.xml", `name ${n.name} is scoped to sheet ${n.scope}, which does not exist`);
    for (const s of referencedSheets(n.formula)) if (!sheetNames.has(s.toLowerCase())) add("bad_defined_name", "error", "xl/workbook.xml", `name ${n.name} refers to sheet "${s}", which does not exist`);
    if (!/^[\p{L}_\\][\p{L}\p{N}_.\\]*$/u.test(n.name) || parseCellRef(n.name.toUpperCase()) || /^(?:R\d*(?:C\d*)?|C\d*)$/i.test(n.name)) add("bad_defined_name", "error", "xl/workbook.xml", `"${n.name}" is not a valid name`);
  }
  for (const d of dupes(names.map((n) => `${n.scope ?? ""}\u0000${n.name.toLowerCase()}`))) add("bad_defined_name", "error", "xl/workbook.xml", `name ${d.split("\u0000")[1]} is defined twice in one scope`);

  const sst = text.get("xl/sharedStrings.xml");
  const stringCount = sst ? (sst.match(/<si>|<si\s[^>]*>|<si\/>/g) ?? []).length : 0;
  if (sst) {
    const root = /<sst\b[^>]*>/.exec(sst)?.[0] ?? "";
    const unique = attrOf(root, "uniqueCount");
    if (unique !== undefined && Number(unique) !== stringCount) add("shared_string_count", "warning", "xl/sharedStrings.xml", `uniqueCount ${unique} but ${stringCount} strings`);
  }
  const styles = text.get("xl/styles.xml");
  const xfCount = styles ? (/<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(styles)?.[1]?.match(/<xf\b/g) ?? []).length : 0;

  let sharedRefs = 0;
  for (const [p, xml] of text) {
    if (!/^xl\/worksheets\/sheet\d+\.xml$/.test(p)) continue;
    let lastRow = 0;
    let badRefs = 0;
    for (const row of xml.matchAll(/<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g)) {
      const r = Number(attrOf(row[0], "r") ?? lastRow + 1);
      if (!(r > lastRow && r <= 1048576)) {
        if (badRefs++ < 3) add("bad_cell_ref", "error", p, `row ${r} comes after row ${lastRow}`);
      }
      lastRow = r;
      let lastCol = 0;
      for (const c of (row[2] ?? "").matchAll(/<c\b([^>]*?)(\/>|>([\s\S]*?)<\/c>)/g)) {
        const ref = attrOf(c[0], "r");
        if (ref !== undefined) {
          const at = parseCellRef(ref);
          if (!at || at[1] !== r || at[0] <= lastCol) {
            if (badRefs++ < 3) add("bad_cell_ref", "error", p, `cell ${ref} is out of order or outside row ${r}`);
          } else lastCol = at[0];
        } else lastCol++;
        const s = attrOf(c[0], "s");
        if (s !== undefined && styles && !(Number(s) >= 0 && Number(s) < xfCount)) {
          if (badRefs++ < 3) add("bad_style_ref", "error", p, `cell ${ref ?? "?"} uses style ${s}; the workbook has ${xfCount}`);
        }
        if (attrOf(c[0], "t") === "s") {
          const v = /<v>([^<]*)<\/v>/.exec(c[3] ?? "")?.[1];
          sharedRefs++;
          if (v === undefined || !(Number(v) >= 0 && Number(v) < stringCount) || !Number.isInteger(Number(v))) {
            if (badRefs++ < 3) add("bad_shared_string_ref", "error", p, `cell ${ref ?? "?"} points at shared string ${v ?? "(none)"}; there are ${stringCount}`);
          }
        }
      }
    }
    const merges = tags(xml, "mergeCell").map((t) => attrOf(t, "ref") ?? "");
    const boxes: [number, number, number, number, string][] = [];
    for (const m of merges) {
      const [a, b] = m.split(":");
      const p1 = parseCellRef(a ?? "");
      const p2 = parseCellRef(b ?? a ?? "");
      if (!p1 || !p2) {
        add("overlapping_merge", "error", p, `merge ${m} is not a valid range`);
        continue;
      }
      const box: [number, number, number, number, string] = [Math.min(p1[0], p2[0]), Math.min(p1[1], p2[1]), Math.max(p1[0], p2[0]), Math.max(p1[1], p2[1]), m];
      for (const o of boxes) {
        if (box[0] <= o[2] && o[0] <= box[2] && box[1] <= o[3] && o[1] <= box[3]) add("overlapping_merge", "error", p, `merges ${o[4]} and ${m} overlap`);
      }
      boxes.push(box);
    }
  }
  if (sst) {
    const root = /<sst\b[^>]*>/.exec(sst)?.[0] ?? "";
    const count = attrOf(root, "count");
    if (count !== undefined && Number(count) < stringCount && Number(count) !== sharedRefs) add("shared_string_count", "warning", "xl/sharedStrings.xml", `count ${count} but ${sharedRefs} cells use shared strings`);
  }

  // Chart series in a workbook point at sheets that exist.
  for (const [p, xml] of text) {
    if (!/^xl\/charts\/chart\d+\.xml$/.test(p)) continue;
    for (const m of xml.matchAll(/<c:f>([^<]*)<\/c:f>/g)) {
      for (const s of referencedSheets(decodeXml(m[1]!))) if (!sheetNames.has(s.toLowerCase())) add("bad_chart_ref", "error", p, `series formula ${decodeXml(m[1]!)} names sheet "${s}", which does not exist`);
    }
  }
}

function docxIssues(text: ReadonlyMap<string, string>, add: Add): void {
  const storyParts = [...text.keys()].filter((p) => /^word\/(?:document|header\d+|footer\d+|footnotes|endnotes|comments)\.xml$/.test(p));
  const numbering = text.get("word/numbering.xml") ?? "";
  const nums = new Set(tags(numbering, "w:num").map((t) => attrOf(t, "w:numId")));
  const abstracts = new Set(tags(numbering, "w:abstractNum").map((t) => attrOf(t, "w:abstractNumId")));
  for (const m of numbering.matchAll(/<w:num\b[^>]*w:numId="(\d+)"[^>]*>([\s\S]*?)<\/w:num>/g)) {
    const a = /<w:abstractNumId w:val="(\d+)"/.exec(m[2]!)?.[1];
    if (a === undefined || !abstracts.has(a)) add("bad_numbering_ref", "error", "word/numbering.xml", `w:num ${m[1]} points at abstractNum ${a ?? "(none)"}, which does not exist`);
  }
  for (const d of dupes([...numbering.matchAll(/<w:num\b[^>]*w:numId="(\d+)"/g)].map((m) => m[1]!))) add("bad_numbering_ref", "error", "word/numbering.xml", `w:numId ${d} is defined twice`);

  const styles = text.get("word/styles.xml") ?? "";
  const styleIds = new Set(tags(styles, "w:style").map((t) => attrOf(t, "w:styleId")));
  for (const d of dupes(tags(styles, "w:style").map((t) => attrOf(t, "w:styleId") ?? ""))) add("missing_style", "error", "word/styles.xml", `style id ${d} is defined twice`);

  const docPrIds: string[] = [];
  for (const p of [...storyParts, "word/styles.xml", "word/numbering.xml"]) {
    const xml = text.get(p);
    if (!xml) continue;
    const missingNums = new Set<string>();
    for (const m of xml.matchAll(/<w:numId w:val="(\d+)"/g)) if (m[1] !== "0" && !nums.has(m[1])) missingNums.add(m[1]!);
    for (const n of missingNums) add("bad_numbering_ref", "error", p, `w:numId ${n} has no w:num in numbering.xml`);
    if (p === "word/numbering.xml") continue;
    const missingStyles = new Set<string>();
    for (const m of xml.matchAll(/<w:(?:pStyle|rStyle|tblStyle) w:val="([^"]*)"/g)) if (!styleIds.has(decodeXml(m[1]!))) missingStyles.add(decodeXml(m[1]!));
    for (const s of missingStyles) add("missing_style", "warning", p, `style ${s} is used but not defined`);
    if (p === "word/styles.xml") continue;
    docPrIds.push(...tags(xml, "wp:docPr").map((t) => attrOf(t, "id") ?? ""));
    const bookmarks = tags(xml, "w:bookmarkStart").map((t) => attrOf(t, "w:id") ?? "");
    for (const d of dupes(bookmarks)) add("duplicate_bookmark_id", "error", p, `bookmark id ${d} is used twice`);
  }
  for (const d of dupes(docPrIds)) add("duplicate_drawing_id", "error", "word/document.xml", `drawing id ${d} is used twice`);
}

function pptxIssues(text: ReadonlyMap<string, string>, add: Add): void {
  const pres = text.get("ppt/presentation.xml");
  if (!pres) return;
  const slideIds = tags(pres, "p:sldId").map((t) => Number(attrOf(t, "id")));
  for (const id of slideIds) if (!(id >= 256 && id < 2147483648)) add("bad_slide_id", "error", "ppt/presentation.xml", `slide id ${id} is outside 256..2147483647`);
  for (const d of dupes(slideIds)) add("bad_slide_id", "error", "ppt/presentation.xml", `slide id ${d} is used twice`);
  const masterIds = tags(pres, "p:sldMasterId").map((t) => Number(attrOf(t, "id")));
  const layoutIds: number[] = [];
  for (const [p, xml] of text) if (/^ppt\/slideMasters\/slideMaster\d+\.xml$/.test(p)) layoutIds.push(...tags(xml, "p:sldLayoutId").map((t) => Number(attrOf(t, "id"))));
  for (const id of [...masterIds, ...layoutIds]) if (!(id >= 2147483648)) add("bad_slide_id", "error", "ppt/presentation.xml", `master or layout id ${id} is below 2147483648`);
  for (const d of dupes([...masterIds, ...layoutIds])) add("bad_slide_id", "error", "ppt/presentation.xml", `master or layout id ${d} is used twice`);
}

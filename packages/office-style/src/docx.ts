import { parseTree, relationships, relsPathOf, type XmlNode, type ZipArchive } from "@vatsonai/office-read";
import type { DocumentLook, TextStyle, Theme } from "./profile";
import type { WritingSample } from "./writing";
import { attr, attrOf, element, elements, hex, onOff, openTag, round } from "./xml";

// Word: page setup from the last section, text styles resolved through their
// basedOn chain over the document defaults, header and footer text with page
// fields marked, the first table's style, the list formats the body uses, and
// the body text split into headings, paragraphs and list items.

const TW_PER_MM = 56.6929;

export interface WordStyle {
  id: string;
  type: string;
  name: string | null;
  basedOn: string | null;
  xml: string;
}

/** Paragraph, table and character styles of styles.xml by id. */
export function wordStyles(xml: string | null): Map<string, WordStyle> {
  const out = new Map<string, WordStyle>();
  for (const s of elements(xml ?? "", "w:style")) {
    const tag = openTag(s, "w:style")!;
    const id = attr(tag, "w:styleId");
    if (!id) continue;
    out.set(id, {
      id,
      type: attr(tag, "w:type") ?? "paragraph",
      name: attrOf(s, "w:name", "w:val") ?? null,
      basedOn: attrOf(s, "w:basedOn", "w:val") ?? null,
      xml: s,
    });
  }
  return out;
}

/** What a paragraph style is for, from its name (Word's built-in names are English in every language) or id. */
export function styleRole(style: Pick<WordStyle, "id" | "name"> | undefined): string {
  if (!style) return "body";
  const name = (style.name ?? style.id).toLowerCase().replace(/\s+/g, " ").trim();
  if (name === "title") return "title";
  if (name === "subtitle") return "subtitle";
  const h = /^heading ?(\d)$/.exec(name);
  if (h) return `heading${h[1]}`;
  if (name === "caption") return "caption";
  if (name === "normal") return "body";
  if (/^list bullet/.test(name)) return "listBullet";
  if (/^list number/.test(name)) return "listNumber";
  if (name === "list paragraph") return "listParagraph";
  return "other";
}

function themeFont(rFonts: string | null, theme: Theme | null): string | null {
  if (!rFonts) return null;
  const ascii = attr(rFonts, "w:ascii") ?? attr(rFonts, "w:hAnsi");
  if (ascii) return ascii;
  const t = attr(rFonts, "w:asciiTheme") ?? attr(rFonts, "w:hAnsiTheme");
  if (!t || !theme) return null;
  return /^major/.test(t) ? theme.fonts.major : theme.fonts.minor;
}

interface Resolved {
  font: string | null;
  sizePt: number | null;
  bold: boolean | null;
  italic: boolean | null;
  allCaps: boolean | null;
  color: string | null;
  spaceBeforePt: number | null;
  spaceAfterPt: number | null;
  lineSpacing: number | null;
  numId: string | null;
  outline: boolean;
}

function readProps(xml: string, theme: Theme | null): Partial<Resolved> {
  const rPr = element(xml, "w:rPr");
  const pPr = element(xml, "w:pPr");
  const out: Partial<Resolved> = {};
  const font = themeFont(openTag(rPr, "w:rFonts"), theme);
  if (font) out.font = font;
  const sz = attrOf(rPr, "w:sz", "w:val");
  if (sz) out.sizePt = Number(sz) / 2;
  const b = onOff(rPr, "w:b");
  if (b !== null) out.bold = b;
  const i = onOff(rPr, "w:i");
  if (i !== null) out.italic = i;
  const caps = onOff(rPr, "w:caps");
  if (caps !== null) out.allCaps = caps;
  const colorTag = openTag(rPr, "w:color");
  if (colorTag) {
    const themeName = attr(colorTag, "w:themeColor");
    const v = hex(attr(colorTag, "w:val"));
    out.color = v ?? (themeName && theme ? ((theme.colors as Record<string, string | null>)[themeSlotOf(themeName)] ?? null) : null);
  }
  const spacing = openTag(pPr, "w:spacing");
  if (spacing) {
    const before = attr(spacing, "w:before");
    const after = attr(spacing, "w:after");
    const line = attr(spacing, "w:line");
    if (before) out.spaceBeforePt = Number(before) / 20;
    if (after) out.spaceAfterPt = Number(after) / 20;
    if (line && (attr(spacing, "w:lineRule") ?? "auto") === "auto") out.lineSpacing = round(Number(line) / 240, 2);
  }
  const numId = attrOf(element(pPr, "w:numPr"), "w:numId", "w:val");
  if (numId) out.numId = numId;
  if (openTag(pPr, "w:outlineLvl")) out.outline = true;
  return out;
}

/** Word theme colour names to theme slots. */
function themeSlotOf(name: string): string {
  const map: Record<string, string> = { text1: "dk1", background1: "lt1", text2: "dk2", background2: "lt2", dark1: "dk1", light1: "lt1", dark2: "dk2", light2: "lt2", hyperlink: "hlink" };
  return map[name] ?? name;
}

/** A style's effective properties: docDefaults, then each basedOn ancestor, then the style. */
export function resolveStyle(id: string, styles: Map<string, WordStyle>, defaults: Partial<Resolved>, theme: Theme | null): Resolved {
  const chain: WordStyle[] = [];
  let at: string | null = id;
  const seen = new Set<string>();
  while (at && styles.has(at) && !seen.has(at)) {
    seen.add(at);
    const s: WordStyle = styles.get(at)!;
    chain.unshift(s);
    at = s.basedOn;
  }
  const base: Resolved = { font: null, sizePt: null, bold: null, italic: null, allCaps: null, color: null, spaceBeforePt: null, spaceAfterPt: null, lineSpacing: null, numId: null, outline: false };
  return chain.reduce<Resolved>((acc, s) => Object.assign(acc, readProps(s.xml, theme)), { ...base, ...defaults });
}

function docDefaults(stylesXml: string | null, theme: Theme | null): Partial<Resolved> {
  const d = element(stylesXml, "w:docDefaults");
  if (!d) return theme?.fonts.minor ? { font: theme.fonts.minor, sizePt: 10 } : { sizePt: 10 };
  const props = readProps(d, theme);
  return { sizePt: 10, font: theme?.fonts.minor ?? null, ...props };
}

const textStyle = (id: string, name: string | null, role: string, r: Resolved): TextStyle => ({
  id,
  name,
  role,
  font: r.font,
  sizePt: r.sizePt,
  bold: r.bold,
  italic: r.italic,
  allCaps: r.allCaps,
  color: r.color,
  spaceBeforePt: r.spaceBeforePt,
  spaceAfterPt: r.spaceAfterPt,
  lineSpacing: r.lineSpacing,
});

function descendants(node: XmlNode, name: string, out: XmlNode[] = [], stopAt?: string): XmlNode[] {
  for (const c of node.children) {
    if (c.name === name) out.push(c);
    else if (c.name !== stopAt) descendants(c, name, out, stopAt);
  }
  return out;
}

function nodeText(node: XmlNode): string {
  if (node.name === "w:t") return node.text;
  if (node.name === "w:tab") return "\t";
  if (node.name === "w:br" || node.name === "w:cr") return " ";
  if (node.name === "w:del" || node.name === "w:instrText" || node.name === "w:delText" || node.name === "w:pPr" || node.name === "w:rPr") return "";
  return node.children.map(nodeText).join("");
}

/** Text of a header or footer part, with page fields as {page} and {pages}. */
function headerPattern(xml: string | null): { text: string; pattern: string } | null {
  if (!xml) return null;
  const marked = xml
    .replace(/<w:fldSimple\b[^>]*w:instr="\s*PAGE\b[^"]*"[^>]*>[\s\S]*?<\/w:fldSimple>/g, "<w:t>{page}</w:t>")
    .replace(/<w:fldSimple\b[^>]*w:instr="\s*NUMPAGES\b[^"]*"[^>]*>[\s\S]*?<\/w:fldSimple>/g, "<w:t>{pages}</w:t>")
    .replace(/<w:instrText[^>]*>\s*PAGE\b[^<]*<\/w:instrText>/g, "<w:t>{page}</w:t>")
    .replace(/<w:instrText[^>]*>\s*NUMPAGES\b[^<]*<\/w:instrText>/g, "<w:t>{pages}</w:t>")
    // The field's cached result sits between separate and end; drop it so the number is not read twice.
    .replace(/<w:fldChar[^>]*w:fldCharType="separate"[^>]*\/>[\s\S]*?<w:fldChar[^>]*w:fldCharType="end"[^>]*\/>/g, "");
  const paragraphs = descendants(parseTree(marked), "w:p").map((p) => nodeText(p).replace(/\s+/g, " ").trim());
  const text = paragraphs.filter(Boolean).join(" / ");
  if (!text) return null;
  return { text, pattern: text.replace(/\d/g, "#") };
}

const PAGE_SIZES: [string, number, number][] = [
  ["A4", 210, 297],
  ["Letter", 215.9, 279.4],
  ["Legal", 215.9, 355.6],
  ["A5", 148, 210],
  ["A3", 297, 420],
];

export function pageSizeName(wMm: number, hMm: number): string {
  const [short, long] = wMm < hMm ? [wMm, hMm] : [hMm, wMm];
  const hit = PAGE_SIZES.find(([, a, b]) => Math.abs(a - short) < 2 && Math.abs(b - long) < 2);
  return hit ? hit[0] : "custom";
}

export interface DocxExtract {
  look: DocumentLook;
  sample: WritingSample;
}

export function extractDocx(zip: ZipArchive, theme: Theme | null): DocxExtract {
  const docXml = zip.text("word/document.xml") ?? "";
  const stylesXml = zip.text("word/styles.xml");
  const numberingXml = zip.text("word/numbering.xml");
  const rels = relationships(zip.text(relsPathOf("word/document.xml")), "word/document.xml");
  const styles = wordStyles(stylesXml);
  const defaults = docDefaults(stylesXml, theme);
  const defaultPara = [...styles.values()].find((s) => s.type === "paragraph" && /w:default="(1|true)"/.test(openTag(s.xml, "w:style") ?? ""));
  const normalId = defaultPara?.id ?? (styles.has("Normal") ? "Normal" : null);

  // Page setup: the last section's properties.
  const sectPrs = elements(docXml, "w:sectPr");
  const sect = sectPrs[sectPrs.length - 1] ?? null;
  let page: DocumentLook["page"] = null;
  if (sect) {
    const pgSz = openTag(sect, "w:pgSz");
    const pgMar = openTag(sect, "w:pgMar");
    const w = Number(attr(pgSz ?? "", "w:w") ?? 11906);
    const h = Number(attr(pgSz ?? "", "w:h") ?? 16838);
    const mm = (v: string | undefined, d: number) => round(Number(v ?? d) / TW_PER_MM, 1);
    page = {
      size: pageSizeName(w / TW_PER_MM, h / TW_PER_MM),
      orientation: (attr(pgSz ?? "", "w:orient") ?? (w > h ? "landscape" : "portrait")) === "landscape" ? "landscape" : "portrait",
      widthMm: round(w / TW_PER_MM, 1),
      heightMm: round(h / TW_PER_MM, 1),
      marginsMm: {
        top: mm(attr(pgMar ?? "", "w:top"), 1440),
        right: mm(attr(pgMar ?? "", "w:right"), 1440),
        bottom: mm(attr(pgMar ?? "", "w:bottom"), 1440),
        left: mm(attr(pgMar ?? "", "w:left"), 1440),
      },
    };
  }
  const partOf = (kind: "header" | "footer") => {
    if (!sect) return null;
    const refs = elements(sect, `w:${kind}Reference`);
    const ref = refs.find((r) => attr(r, "w:type") === "default") ?? refs[0];
    const target = ref ? rels.get(attr(ref, "r:id") ?? "")?.target : undefined;
    return target ? zip.text(target) : null;
  };

  // Styles that matter for a copy: body, title, subtitle, headings, caption, list styles.
  const wanted = new Set(["title", "subtitle", "heading1", "heading2", "heading3", "heading4", "caption", "listBullet", "listNumber"]);
  const textStyles: TextStyle[] = [];
  for (const s of styles.values()) {
    if (s.type !== "paragraph") continue;
    const role = styleRole(s);
    if (!wanted.has(role)) continue;
    textStyles.push(textStyle(s.id, s.name, role, resolveStyle(s.id, styles, defaults, theme)));
  }
  const order = (r: string) => ["title", "subtitle", "heading1", "heading2", "heading3", "heading4", "caption", "listBullet", "listNumber"].indexOf(r);
  textStyles.sort((a, b) => order(a.role) - order(b.role) || a.id.localeCompare(b.id));
  const body = normalId ? textStyle(normalId, styles.get(normalId)?.name ?? null, "body", resolveStyle(normalId, styles, defaults, theme)) : null;

  // Body walk.
  const tree = parseTree(docXml);
  const bodyNode = descendants(tree, "w:body")[0];
  const headings: string[] = [];
  const paragraphs: string[] = [];
  const bullets: string[] = [];
  const other: string[] = [];
  const langCounts = new Map<string, number>();
  const usedNumIds: string[] = [];
  let numberedHeadings = false;
  const defaultLang = attrOf(element(stylesXml, "w:docDefaults"), "w:lang", "w:val");
  if (defaultLang) langCounts.set(defaultLang, 1);

  const walk = (node: XmlNode, inTable: boolean) => {
    for (const c of node.children) {
      if (c.name === "w:tbl") walk(c, true);
      else if (c.name === "w:p") {
        const text = nodeText(c).replace(/\s+/g, " ").trim();
        for (const r of descendants(c, "w:lang")) {
          const v = attr(r.tag, "w:val");
          if (v) langCounts.set(v, (langCounts.get(v) ?? 0) + text.length);
        }
        if (!text) continue;
        if (inTable) {
          other.push(text);
          continue;
        }
        const pPr = c.children.find((n) => n.name === "w:pPr");
        const styleId = pPr ? attr(pPr.children.find((n) => n.name === "w:pStyle")?.tag ?? "", "w:val") : undefined;
        const style = styleId ? styles.get(styleId) : undefined;
        const role = styleRole(style);
        const resolved = styleId ? resolveStyle(styleId, styles, defaults, theme) : null;
        const ownNum = pPr ? descendants(pPr, "w:numId")[0] : undefined;
        const numId = (ownNum ? attr(ownNum.tag, "w:val") : undefined) ?? resolved?.numId ?? null;
        const isHeading = role === "title" || /^heading/.test(role) || (resolved?.outline ?? false) || (pPr ? descendants(pPr, "w:outlineLvl").length > 0 : false);
        if (isHeading) {
          if (role !== "title") headings.push(text);
          if (numId && numId !== "0" && role !== "title") numberedHeadings = true;
        } else if ((numId && numId !== "0") || role === "listBullet" || role === "listNumber") {
          bullets.push(text);
          if (numId) usedNumIds.push(numId);
        } else {
          paragraphs.push(text);
        }
      } else if (c.name !== "w:sectPr") walk(c, inTable);
    }
  };
  if (bodyNode) walk(bodyNode, false);

  // Lists: the first bullet and first numbered definition the body uses (else the List Bullet / List Number styles').
  const listOf = (want: "bullet" | "number"): DocumentLook["lists"]["bullet"] => {
    const styleRoleWanted = want === "bullet" ? "listBullet" : "listNumber";
    const styleIds = [...styles.values()].filter((s) => styleRole(s) === styleRoleWanted);
    const candidates = [...usedNumIds, ...styleIds.map((s) => resolveStyle(s.id, styles, defaults, theme).numId).filter((n): n is string => !!n)];
    for (const numId of candidates) {
      const lvl = levelZero(numberingXml, numId);
      if (!lvl) continue;
      const isBullet = lvl.format === "bullet";
      if ((want === "bullet") !== isBullet) continue;
      const carrier = styleIds.find((s) => resolveStyle(s.id, styles, defaults, theme).numId === numId);
      return { ...lvl, style: carrier?.id ?? null };
    }
    return null;
  };

  // Table: the first table's style, its header row fill and weight, and its border kind.
  let table: DocumentLook["table"] = null;
  const firstTable = element(docXml, "w:tbl");
  if (firstTable) {
    const tblPr = element(firstTable, "w:tblPr");
    const styleId = attrOf(tblPr, "w:tblStyle", "w:val") ?? null;
    const firstRow = element(firstTable, "w:tr");
    const fill = hex(attrOf(firstRow, "w:shd", "w:fill"));
    const styleXml = styleId ? styles.get(styleId)?.xml : undefined;
    const styleHeader = styleXml ? (elements(styleXml, "w:tblStylePr").find((t) => attr(t, "w:type") === "firstRow") ?? null) : null;
    const borders = element(tblPr, "w:tblBorders") ?? element(styleXml, "w:tblBorders");
    table = {
      style: styleId ? (styles.get(styleId)?.name ?? styleId) : null,
      headerFill: fill ?? hex(attrOf(styleHeader, "w:shd", "w:fill")),
      headerBold: onOff(firstRow, "w:b") ?? onOff(styleHeader, "w:b"),
      borders: borderKind(borders),
    };
  }

  const declaredLangs = [...langCounts].sort((a, b) => b[1] - a[1]).map(([l]) => l);
  return {
    look: {
      page,
      body,
      styles: textStyles,
      header: headerPattern(partOf("header")),
      footer: headerPattern(partOf("footer")),
      table,
      lists: { bullet: listOf("bullet"), number: listOf("number") },
      numberedHeadings,
    },
    sample: { headings, paragraphs, bullets, other, declaredLangs },
  };
}

function borderKind(borders: string | null): string | null {
  if (!borders) return null;
  const on = (side: string) => {
    const v = attrOf(borders, `w:${side}`, "w:val");
    return !!v && v !== "none" && v !== "nil";
  };
  const h = on("insideH");
  const v = on("insideV");
  const box = on("top") && on("bottom") && on("left") && on("right");
  if (h && v) return "grid";
  if (h) return box ? "box and rows" : "rows";
  if (box) return "box";
  if (on("top") || on("bottom")) return "top and bottom";
  return "none";
}

/** Level 0 of a numbering instance: format, level text, colour, font. */
function levelZero(numberingXml: string | null, numId: string): { format: string; text: string; color: string | null; font: string | null } | null {
  if (!numberingXml) return null;
  const num = elements(numberingXml, "w:num").find((n) => attr(n, "w:numId") === numId);
  const abstractId = attrOf(num, "w:abstractNumId", "w:val");
  if (abstractId === undefined) return null;
  const abstract = elements(numberingXml, "w:abstractNum").find((a) => attr(a, "w:abstractNumId") === abstractId);
  const lvl = abstract ? (elements(abstract, "w:lvl").find((l) => attr(l, "w:ilvl") === "0") ?? null) : null;
  if (!lvl) return null;
  const rPr = element(lvl, "w:rPr");
  return {
    format: attrOf(lvl, "w:numFmt", "w:val") ?? "decimal",
    text: attrOf(lvl, "w:lvlText", "w:val") ?? "",
    color: hex(attrOf(rPr, "w:color", "w:val")),
    font: attrOf(rPr, "w:rFonts", "w:ascii") ?? null,
  };
}

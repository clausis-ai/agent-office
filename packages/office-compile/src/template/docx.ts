import type { DocumentSpec } from "@vatsonai/office-spec";
import { wordStyleRole, wordStyles, type WordStyle } from "@vatsonai/office-style";
import { copyPart, Package } from "./package";
import { bodyBlocks, mainPart, setCoreProperties, setMainContentType } from "./shared";

// Word template inheritance. The output starts as the template package: its
// styles.xml, numbering.xml, theme, settings, fonts, headers, footers and the
// last section's page setup stay as they are. Only the body is replaced, with
// the compiled document's blocks mapped onto the template's own styles:
//
// - Title, Subtitle, Heading 1..3, Caption: the template paragraph style with
//   the same role (matched by built-in name, so "heading 1" with any id, e.g.
//   a localised "berschrift1"); when missing, our style is added without its
//   font and colour, so the template theme still decides those.
// - Lists: the template's List Bullet / List Number style and its numbering
//   (each numbered list restarts at 1 through a new numbering instance on the
//   template's definition); else a bullet or decimal definition the template
//   has; else our definition is added.
// - Tables: the table style of the template's first table, else its first
//   custom table style; our borders and header shading give way to it.
// - Header and footer: the template's. The spec's text is used only when the
//   template has none.
//
// Not inherited: the template's body text, comments, images and other parts
// only that body used (dropped), earlier sections' page setup (one section),
// and the template's core properties (title, author, description: ours).

export interface TemplateNote {
  message: string;
}

const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/** Body parts of the compiled document, in spec order. */
type Piece =
  | { kind: "title" | "subtitle" | "paragraph" | "pageBreak" | "caption" | "spacer"; xml: string }
  | { kind: "heading"; level: 1 | 2 | 3; xml: string }
  | { kind: "item"; list: number; style: "bullet" | "number"; xml: string }
  | { kind: "table"; xml: string };

function pieces(blocks: string[], spec: DocumentSpec): Piece[] {
  const out: Piece[] = [];
  let i = 0;
  const next = () => blocks[i++] ?? "";
  out.push({ kind: "title", xml: next() });
  if (spec.subtitle) out.push({ kind: "subtitle", xml: next() });
  let list = 0;
  for (const b of spec.blocks) {
    if (b.kind === "heading") out.push({ kind: "heading", level: b.level, xml: next() });
    else if (b.kind === "paragraph") out.push({ kind: "paragraph", xml: next() });
    else if (b.kind === "pageBreak") out.push({ kind: "pageBreak", xml: next() });
    else if (b.kind === "list") {
      list++;
      for (const _ of b.items) out.push({ kind: "item", list, style: b.style === "bullet" ? "bullet" : "number", xml: next() });
    } else if (b.kind === "table") {
      out.push({ kind: "table", xml: next() });
      out.push({ kind: b.caption ? "caption" : "spacer", xml: next() });
    }
  }
  return out;
}

function setStyle(p: string, id: string): string {
  if (/<w:pStyle\b/.test(p)) return p.replace(/<w:pStyle w:val="[^"]*"\/>/, () => `<w:pStyle w:val="${id}"/>`);
  if (/<w:pPr>/.test(p)) return p.replace("<w:pPr>", () => `<w:pPr><w:pStyle w:val="${id}"/>`);
  return p.replace(/^<w:p(\s[^>]*)?>/, (m) => `${m}<w:pPr><w:pStyle w:val="${id}"/></w:pPr>`);
}

/** Drops direct run colour and size so the paragraph style decides them. */
const plainRuns = (p: string) => p.replace(/<w:color w:val="[^"]*"\/>/g, "").replace(/<w:szCs? w:val="\d+"\/>/g, "").replace(/<w:rPr><\/w:rPr>/g, "");

/**
 * Why a template cannot carry this spec yet, or null. The template pass maps
 * one body piece per block and copies no parts, so tables of contents, images,
 * sections, definitions, clause numbering, comments and notes are left out.
 */
export function docxTemplateUnsupported(spec: DocumentSpec): string | null {
  const kinds = new Set<string>();
  for (const b of spec.blocks) {
    if (b.kind === "toc" || b.kind === "image" || b.kind === "section" || b.kind === "definitions") kinds.add(b.kind === "toc" ? "a table of contents" : b.kind === "image" ? "images" : b.kind === "section" ? "sections" : "definitions");
    if (b.kind === "list" && b.style === "clauses") kinds.add("clause numbering");
  }
  if (spec.comments?.length) kinds.add("comments");
  if (/"(footnote|endnote)":/.test(JSON.stringify(spec.blocks))) kinds.add("footnotes or endnotes");
  return kinds.size ? [...kinds].join(", ") : null;
}

export async function applyDocxTemplate(ours: Uint8Array, template: Uint8Array, spec: DocumentSpec): Promise<{ bytes: Uint8Array; notes: TemplateNote[] }> {
  const notes: TemplateNote[] = [];
  const tpl = await Package.load(template);
  const src = await Package.load(ours, false);
  const main = (await mainPart(tpl)) ?? "word/document.xml";
  const tplDoc = await tpl.text(main);
  if (!tplDoc || !/<w:body\b/.test(tplDoc)) throw new Error("The template is not a Word document");
  const ourDoc = (await src.text("word/document.xml"))!;
  const docRels = await tpl.rels(main);
  const relOf = (type: string) => docRels.find((r) => r.type === `${REL}/${type}`)?.target;

  // Styles.
  const stylesPart = relOf("styles") ?? "word/styles.xml";
  let stylesXml = (await tpl.text(stylesPart)) ?? `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:styles xmlns:w="${W_NS}"></w:styles>`;
  const tplStyles = wordStyles(stylesXml);
  const ourStyles = wordStyles(await src.text("word/styles.xml"));
  const defaultPara = [...tplStyles.values()].find((s) => s.type === "paragraph" && /w:default="(1|true)"/.test(s.xml.slice(0, 200)))?.id ?? "Normal";
  const added: string[] = [];
  const byRole = (role: string, type = "paragraph") => [...tplStyles.values()].find((s) => s.type === type && wordStyleRole(s) === role);
  /** The template's style for a role, or ours added to the template (font and colour removed). */
  const styleFor = (role: string, ourId: string | null): string | null => {
    const hit = byRole(role);
    if (hit) return hit.id;
    const mine = ourId ? ourStyles.get(ourId) : undefined;
    if (!mine) return null;
    let id = mine.id;
    while (tplStyles.has(id)) id = `${id}X`;
    const xml = mine.xml
      .replace(/w:styleId="[^"]*"/, () => `w:styleId="${id}"`)
      .replace(/<w:rFonts\b[^>]*\/>/g, "")
      .replace(/<w:color\b[^>]*\/>/g, "")
      .replace(/<w:basedOn w:val="[^"]*"\/>/, () => `<w:basedOn w:val="${defaultPara}"/>`);
    stylesXml = stylesXml.replace(/<\/w:styles>\s*$/, () => `${xml}</w:styles>`);
    tplStyles.set(id, { ...mine, id, xml } as WordStyle);
    added.push(mine.name ?? id);
    return id;
  };
  const memo = new Map<string, string | null>();
  const styleOnce = (role: string, ourId: string) => {
    if (!memo.has(role)) memo.set(role, styleFor(role, ourId));
    return memo.get(role)!;
  };
  const ids = {
    title: styleOnce("title", "Title"),
    heading: (level: 1 | 2 | 3) => styleOnce(`heading${level}`, `Heading${level}`),
    subtitle: byRole("subtitle")?.id ?? null,
    caption: byRole("caption")?.id ?? null,
  };

  // Numbering.
  const numberingPart = relOf("numbering");
  let numberingXml = numberingPart ? ((await tpl.text(numberingPart)) ?? "") : "";
  const ourNumbering = (await src.text("word/numbering.xml")) ?? "";
  const abstractOf = (xml: string, numId: string) => new RegExp(`<w:num w:numId="${numId}"[^>]*>\\s*<w:abstractNumId w:val="(\\d+)"`).exec(xml)?.[1] ?? null;
  const lvl0Format = (xml: string, abstractId: string) => {
    const a = new RegExp(`<w:abstractNum\\b[^>]*w:abstractNumId="${abstractId}"[^>]*>([\\s\\S]*?)</w:abstractNum>`).exec(xml)?.[1] ?? "";
    return /<w:lvl w:ilvl="0"[\s\S]*?<w:numFmt w:val="([^"]+)"/.exec(a)?.[1] ?? null;
  };
  const styleNumId = (s: WordStyle | undefined) => (s ? (/<w:numId w:val="(\d+)"/.exec(s.xml)?.[1] ?? null) : null);
  const maxId = (xml: string, re: RegExp) => Math.max(0, ...[...xml.matchAll(re)].map((m) => Number(m[1])));
  let nextNum = maxId(numberingXml, /<w:num w:numId="(\d+)"/g) + 1;
  let nextAbstract = maxId(numberingXml, /w:abstractNumId="(\d+)"/g) + 1;
  const addNum = (abstractId: string, restart: boolean) => {
    const id = String(nextNum++);
    const override = restart ? '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride>' : "";
    numberingXml = numberingXml.replace(/<\/w:numbering>\s*$/, () => `<w:num w:numId="${id}"><w:abstractNumId w:val="${abstractId}"/>${override}</w:num></w:numbering>`);
    return id;
  };
  if (!numberingXml) numberingXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:numbering xmlns:w="${W_NS}"></w:numbering>`;
  const listSource = (style: "bullet" | "number") => {
    const styleRoleName = style === "bullet" ? "listBullet" : "listNumber";
    const s = byRole(styleRoleName);
    const fromStyle = styleNumId(s);
    const abstractFromStyle = fromStyle ? abstractOf(numberingXml, fromStyle) : null;
    if (s && abstractFromStyle) return { styleId: s.id, abstractId: abstractFromStyle };
    // Any definition of the right kind the template has.
    for (const m of numberingXml.matchAll(/<w:abstractNum\b[^>]*w:abstractNumId="(\d+)"/g)) {
      const fmt = lvl0Format(numberingXml, m[1]!);
      if (fmt && (fmt === "bullet") === (style === "bullet") && !/<w:pStyle\b/.test(abstractBody(numberingXml, m[1]!))) {
        return { styleId: styleOnce("listParagraph", "ListParagraph"), abstractId: m[1]! };
      }
    }
    // Ours, added to the template.
    const ourNumId = /<w:numId w:val="(\d+)"/.exec(pieces(bodyBlocks(ourDoc), spec).find((p) => p.kind === "item" && p.style === style)?.xml ?? "")?.[1];
    const ourAbstract = ourNumId ? abstractOf(ourNumbering, ourNumId) : null;
    const body = ourAbstract ? new RegExp(`<w:abstractNum\\b[^>]*w:abstractNumId="${ourAbstract}"[^>]*>[\\s\\S]*?</w:abstractNum>`).exec(ourNumbering)?.[0] : null;
    if (!body) return null;
    const id = String(nextAbstract++);
    // Attributes in a prefix the template's numbering root does not declare (ours carries w15:) are dropped.
    const root = /<w:numbering\b[^>]*>/.exec(numberingXml)?.[0] ?? "";
    const copy = body
      .replace(/w:abstractNumId="\d+"/, () => `w:abstractNumId="${id}"`)
      .replace(/\s+(\w+):[\w-]+="[^"]*"/g, (m, prefix: string) => (prefix === "w" || root.includes(`xmlns:${prefix}=`) ? m : ""));
    // abstractNum elements must come before num elements.
    numberingXml = /<w:num\b/.test(numberingXml) ? numberingXml.replace(/<w:num\b/, () => `${copy}<w:num`) : numberingXml.replace(/<\/w:numbering>\s*$/, () => `${copy}</w:numbering>`);
    notes.push({ message: `The template has no ${style === "bullet" ? "bullet" : "numbered"} list format; the default one was added.` });
    return { styleId: styleOnce("listParagraph", "ListParagraph"), abstractId: id };
  };
  function abstractBody(xml: string, id: string) {
    return new RegExp(`<w:abstractNum\\b[^>]*w:abstractNumId="${id}"[^>]*>([\\s\\S]*?)</w:abstractNum>`).exec(xml)?.[1] ?? "";
  }

  // Table style: the template's first table's, else its first custom table style.
  const usedTableStyle = /<w:tblStyle w:val="([^"]+)"/.exec(tplDoc)?.[1];
  const tableStyle =
    (usedTableStyle && tplStyles.has(usedTableStyle) ? usedTableStyle : undefined) ??
    [...tplStyles.values()].find((s) => s.type === "table" && !/w:default="(1|true)"/.test(s.xml.slice(0, 200)) && !/^table ?grid$/i.test(s.name ?? ""))?.id ??
    null;

  // Body.
  const listNums = new Map<number, string>();
  const lists = { bullet: undefined as ReturnType<typeof listSource> | undefined, number: undefined as ReturnType<typeof listSource> | undefined };
  const out: string[] = [];
  for (const p of pieces(bodyBlocks(ourDoc), spec)) {
    switch (p.kind) {
      case "title":
        out.push(ids.title ? setStyle(p.xml, ids.title) : p.xml);
        break;
      case "subtitle":
        out.push(ids.subtitle ? plainRuns(setStyle(p.xml.replace(/<w:pPr>[\s\S]*?<\/w:pPr>/, ""), ids.subtitle)) : p.xml);
        break;
      case "heading": {
        const id = ids.heading(p.level);
        out.push(id ? setStyle(p.xml, id) : p.xml);
        break;
      }
      case "caption":
        out.push(ids.caption ? plainRuns(setStyle(p.xml.replace(/<w:pPr>[\s\S]*?<\/w:pPr>/, ""), ids.caption)) : p.xml);
        break;
      case "item": {
        lists[p.style] ??= listSource(p.style);
        const source = lists[p.style];
        if (!source) {
          out.push(p.xml);
          break;
        }
        let numId = listNums.get(p.list);
        if (!numId) {
          numId = addNum(source.abstractId, p.style === "number");
          listNums.set(p.list, numId);
        }
        const ilvl = /<w:ilvl w:val="(\d+)"/.exec(p.xml)?.[1] ?? "0";
        const pPr = `<w:pPr>${source.styleId ? `<w:pStyle w:val="${source.styleId}"/>` : ""}<w:numPr><w:ilvl w:val="${ilvl}"/><w:numId w:val="${numId}"/></w:numPr></w:pPr>`;
        out.push(p.xml.replace(/<w:pPr>[\s\S]*?<\/w:pPr>/, pPr));
        break;
      }
      case "table":
        out.push(tableStyle ? styledTable(p.xml, tableStyle) : p.xml);
        break;
      default:
        out.push(p.xml);
    }
  }

  // The template's last section (page setup, header and footer references) closes the body.
  const sects = [...tplDoc.matchAll(/<w:sectPr\b[\s\S]*?<\/w:sectPr>|<w:sectPr\b[^>]*\/>/g)].map((m) => m[0]);
  let sectPr = sects[sects.length - 1] ?? (/<w:sectPr\b[\s\S]*?<\/w:sectPr>/.exec(ourDoc)?.[0] ?? "").replace(/<w:(header|footer)Reference\b[^>]*\/>/g, "");
  for (const kind of ["header", "footer"] as const) {
    if (new RegExp(`<w:${kind}Reference\\b`).test(sectPr) || !spec[kind]) continue;
    const ourPart = (await src.rels("word/document.xml")).find((r) => r.type === `${REL}/${kind}`)?.target;
    if (!ourPart) continue;
    const part = await copyPart(src, tpl, ourPart, () => null);
    const id = await tpl.freeRelId(main);
    const rels = await tpl.rels(main);
    tpl.setRels(main, [...rels, { id, type: `${REL}/${kind}`, target: part, external: false }]);
    sectPr = sectPr.replace(/^<w:sectPr\b[^>]*?(\/?)>/, (m, selfClose: string) => (selfClose ? `${m.slice(0, -2)}><w:${kind}Reference w:type="default" r:id="${id}"/></w:sectPr>` : `${m}<w:${kind}Reference w:type="default" r:id="${id}"/>`));
  }
  if (sects.length > 0 && spec.header && /<w:headerReference\b/.test(sects[sects.length - 1]!)) notes.push({ message: "The template's header was kept; the spec's header text was not used." });
  if (sects.length > 0 && spec.footer && /<w:footerReference\b/.test(sects[sects.length - 1]!)) notes.push({ message: "The template's footer was kept; the spec's footer text was not used." });

  let docXml = tplDoc.replace(/(<w:body\b[^>]*>)[\s\S]*<\/w:body>/, (_, open: string) => `${open}${out.join("")}${sectPr}</w:body>`);
  if (!/xmlns:r=/.test(docXml.slice(0, 2000))) docXml = docXml.replace(/<w:document\b/, () => `<w:document xmlns:r="${R_NS}"`);
  tpl.set(main, docXml);

  // Links only the old body used (images, links, comments, charts) go, then whatever nothing reaches.
  const KEEP = /\/(styles|numbering|settings|webSettings|fontTable|theme|footnotes|endnotes|header|footer|customXml|glossaryDocument|people|stylesWithEffects)$/;
  const current = await tpl.rels(main);
  tpl.setRels(
    main,
    current.filter((r) => KEEP.test(r.type) || docXml.includes(`"${r.id}"`)),
  );
  if (!numberingPart && /<w:num\b/.test(numberingXml)) {
    tpl.set("word/numbering.xml", numberingXml);
    await tpl.setOverride("word/numbering.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml");
    const rels = await tpl.rels(main);
    tpl.setRels(main, [...rels, { id: await tpl.freeRelId(main), type: `${REL}/numbering`, target: "word/numbering.xml", external: false }]);
  } else if (numberingPart) {
    tpl.set(numberingPart, numberingXml);
  }

  // The document's language on the template defaults.
  stylesXml = setDefaultLang(stylesXml, spec.lang);
  tpl.set(stylesPart, stylesXml);
  if (added.length) notes.push({ message: `The template has no ${added.join(", ")} style; a plain one was added.` });

  await setMainContentType(tpl, main, "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml");
  await setCoreProperties(tpl, spec.title, spec.lang);
  await tpl.collectGarbage();
  return { bytes: await tpl.write(), notes };
}

function styledTable(tbl: string, styleId: string): string {
  return tbl
    .replace(/<w:tblBorders>[\s\S]*?<\/w:tblBorders>/, "")
    .replace(/<w:tblPr>/, () => `<w:tblPr><w:tblStyle w:val="${styleId}"/>`)
    .replace(/<\/w:tblPr>/, '<w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/></w:tblPr>')
    .replace(/<w:shd\b[^>]*\/>/g, "");
}

function setDefaultLang(stylesXml: string, lang: string): string {
  const tag = `<w:lang w:val="${lang}" w:eastAsia="${lang}"/>`;
  if (/<w:rPrDefault>[\s\S]*?<w:lang\b[^>]*\/>/.test(stylesXml)) {
    return stylesXml.replace(/(<w:rPrDefault>[\s\S]*?)<w:lang\b[^>]*\/>/, (_m: string, g1: string) => `${g1}${tag}`);
  }
  if (/<w:rPrDefault>\s*<w:rPr>/.test(stylesXml)) return stylesXml.replace(/<w:rPrDefault>\s*<w:rPr>/, () => `<w:rPrDefault><w:rPr>${tag}`);
  if (/<w:docDefaults>/.test(stylesXml)) return stylesXml.replace(/<w:docDefaults>/, () => `<w:docDefaults><w:rPrDefault><w:rPr>${tag}</w:rPr></w:rPrDefault>`);
  return stylesXml.replace(/(<w:styles\b[^>]*>)/, (_m: string, g1: string) => `${g1}<w:docDefaults><w:rPrDefault><w:rPr>${tag}</w:rPr></w:rPrDefault></w:docDefaults>`);
}

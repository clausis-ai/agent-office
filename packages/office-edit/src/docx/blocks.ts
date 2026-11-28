import { PALETTE, splitPlaceholders, type DocumentBlock, type Inline } from "@vatsonai/office-spec";
import { OfficePackage } from "../package";
import type { TrackInfo } from "../runs";
import { attr, descendants, escapeAttr, escapeText, kid, kids, parseXml, path } from "../xml";
import { hasStyle, headingStyleId } from "./model";

// DocumentSpec blocks as WordprocessingML that uses the target document's own
// styles: its heading styles, its list numbering (a numbered list restarts at
// 1), its table grid style when it has one, and its default language for
// numbers. New text inherits the document's fonts and spacing.

const NUMBERING_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering";
const NUMBERING_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml";
const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

export interface BlockContext {
  pkg: OfficePackage;
  docPart: string;
  track?: TrackInfo;
  /** Text width in twips, for table columns. */
  width: number;
  lang: string;
}

const track = (t: TrackInfo, kind: "ins" | "del") => `<w:${kind} w:id="${t.nextId()}" w:author="${escapeAttr(t.author)}" w:date="${t.date}"/>`;

function runsXml(ctx: BlockContext, text: Inline, extra = ""): string {
  const runs = typeof text === "string" ? [text] : text;
  const out: string[] = [];
  for (const r of runs) {
    const run = typeof r === "string" ? { text: r } : r;
    const parts = run.placeholder ? [{ text: `[${run.text.replace(/^\[+|\]+$/g, "")}]`, placeholder: true }] : splitPlaceholders(run.text);
    for (const p of parts) {
      if (!p.text) continue;
      // A placeholder looks as in a made document: bold, in the placeholder colour, no highlight.
      const bold = run.bold || p.placeholder;
      const props = `${bold ? "<w:b/><w:bCs/>" : ""}${run.italic ? "<w:i/><w:iCs/>" : ""}${p.placeholder ? `<w:color w:val="${PALETTE.placeholder}"/>` : ""}${extra}`;
      const xml = `<w:r>${props ? `<w:rPr>${props}</w:rPr>` : ""}<w:t xml:space="preserve">${escapeText(p.text)}</w:t></w:r>`;
      out.push(ctx.track ? `<w:ins w:id="${ctx.track.nextId()}" w:author="${escapeAttr(ctx.track.author)}" w:date="${ctx.track.date}">${xml}</w:ins>` : xml);
    }
  }
  return out.join("");
}

function paragraph(ctx: BlockContext, pPr: string, runs: string): string {
  const mark = ctx.track ? `<w:rPr>${track(ctx.track, "ins")}</w:rPr>` : "";
  const props = pPr + mark;
  return `<w:p>${props ? `<w:pPr>${props}</w:pPr>` : ""}${runs}</w:p>`;
}

/** A heading style id for the level, added to the styles part when the document has none. */
function headingStyle(ctx: BlockContext, level: number): string {
  const found = headingStyleId(ctx.pkg, ctx.docPart, level);
  if (found) return found;
  const id = `Heading${level}`;
  if (hasStyle(ctx.pkg, ctx.docPart, id)) return id;
  const part = ctx.pkg.related(ctx.docPart, "styles")[0]?.name;
  if (!part) return id;
  const size = [0, 32, 28, 24][level] ?? 24;
  const style = `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="heading ${level}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="9"/><w:qFormat/><w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="240" w:after="120"/><w:outlineLvl w:val="${level - 1}"/></w:pPr><w:rPr><w:b/><w:bCs/><w:sz w:val="${size}"/><w:szCs w:val="${size}"/></w:rPr></w:style>`;
  const xml = ctx.pkg.need(part);
  ctx.pkg.write(part, xml.replace(/<\/w:styles>\s*$/, `${style}</w:styles>`));
  return id;
}

interface Numbering {
  part: string;
  xml: string;
}

function numbering(ctx: BlockContext): Numbering {
  const found = ctx.pkg.related(ctx.docPart, "numbering")[0]?.name;
  if (found) return { part: found, xml: ctx.pkg.need(found) };
  const part = OfficePackage.resolve(ctx.docPart, "numbering.xml");
  const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:numbering xmlns:w="${W_NS}"></w:numbering>`;
  ctx.pkg.write(part, xml);
  ctx.pkg.addRel(ctx.docPart, NUMBERING_TYPE, "numbering.xml");
  ctx.pkg.addOverride(part, NUMBERING_CT);
  return { part, xml };
}

function abstractFormats(n: Numbering): Map<string, string> {
  const root = parseXml(n.xml);
  const out = new Map<string, string>();
  for (const a of descendants(root, "abstractNum")) {
    const lvl0 = kids(a, "lvl").find((l) => attr(n.xml, l, "w:ilvl") === "0");
    const fmt = lvl0 && kid(lvl0, "numFmt");
    out.set(attr(n.xml, a, "w:abstractNumId") ?? "", fmt ? (attr(n.xml, fmt, "w:val") ?? "") : "");
  }
  return out;
}

const INDENT = (lvl: number) => `<w:pPr><w:ind w:left="${720 + lvl * 360}" w:hanging="360"/></w:pPr>`;

function newAbstract(id: number, style: "bullet" | "number"): string {
  const lvls = [0, 1, 2]
    .map((l) =>
      style === "bullet"
        ? `<w:lvl w:ilvl="${l}"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="${["•", "◦", "▪"][l]}"/><w:lvlJc w:val="left"/>${INDENT(l)}</w:lvl>`
        : `<w:lvl w:ilvl="${l}"><w:start w:val="1"/><w:numFmt w:val="${["decimal", "lowerLetter", "lowerRoman"][l]}"/><w:lvlText w:val="%${l + 1}."/><w:lvlJc w:val="left"/>${INDENT(l)}</w:lvl>`,
    )
    .join("");
  return `<w:abstractNum w:abstractNumId="${id}"><w:multiLevelType w:val="hybridMultilevel"/>${lvls}</w:abstractNum>`;
}

/** A numId for a new list: a bullet list reuses the document's bullets; a numbered list gets its own num (restarts at 1). */
function listNumId(ctx: BlockContext, style: "bullet" | "number"): string {
  let n = numbering(ctx);
  const formats = abstractFormats(n);
  const root = parseXml(n.xml);
  const nums = descendants(root, "num").map((x) => ({
    id: attr(n.xml, x, "w:numId") ?? "",
    abstract: (() => {
      const a = kid(x, "abstractNumId");
      return a ? (attr(n.xml, a, "w:val") ?? "") : "";
    })(),
  }));
  const want = (fmt: string) => (style === "bullet" ? fmt === "bullet" : fmt !== "bullet" && fmt !== "none" && fmt !== "");
  if (style === "bullet") {
    const hit = nums.find((x) => want(formats.get(x.abstract) ?? ""));
    if (hit) return hit.id;
  }
  let abstract = [...formats.entries()].find(([, fmt]) => want(fmt))?.[0];
  let xml = n.xml;
  if (abstract === undefined) {
    const id = Math.max(-1, ...[...formats.keys()].map(Number)) + 1;
    abstract = String(id);
    const firstNum = descendants(parseXml(xml), "num")[0];
    const at = firstNum ? firstNum.start : xml.lastIndexOf("</w:numbering>");
    xml = xml.slice(0, at) + newAbstract(id, style) + xml.slice(at);
  }
  const numId = String(Math.max(0, ...nums.map((x) => Number(x.id))) + 1);
  const restart = style === "number" ? `<w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride>` : "";
  const num = `<w:num w:numId="${numId}"><w:abstractNumId w:val="${abstract}"/>${restart}</w:num>`;
  const cleanup = descendants(parseXml(xml), "numIdMacAtCleanup")[0];
  const at = cleanup ? cleanup.start : xml.lastIndexOf("</w:numbering>");
  xml = xml.slice(0, at) + num + xml.slice(at);
  ctx.pkg.write(n.part, xml);
  n = { part: n.part, xml };
  return numId;
}

function cellText(v: string | number | null, lang: string): string {
  if (v === null) return "";
  if (typeof v === "number") return new Intl.NumberFormat(lang, { maximumFractionDigits: 2 }).format(v);
  return v;
}

function table(ctx: BlockContext, b: Extract<DocumentBlock, { kind: "table" }>): string {
  const cols = b.columns.length;
  const grid = Math.floor(ctx.width / cols);
  const grid2 = hasStyle(ctx.pkg, ctx.docPart, "TableGrid");
  const borders = grid2
    ? ""
    : `<w:tblBorders>${["top", "left", "bottom", "right", "insideH", "insideV"].map((s) => `<w:${s} w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>`).join("")}</w:tblBorders>`;
  const tPr = `<w:tblPr>${grid2 ? '<w:tblStyle w:val="TableGrid"/>' : ""}<w:tblW w:w="${grid * cols}" w:type="dxa"/>${borders}<w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/></w:tblPr>`;
  const numeric = b.columns.map((_, i) => b.rows.every((r) => r[i] === null || r[i] === undefined || typeof r[i] === "number"));
  const align = (i: number) => b.align?.[i] ?? (numeric[i] ? "right" : "left");
  const trMark = ctx.track ? track(ctx.track, "ins") : "";
  const cell = (text: string, i: number, bold: boolean) => {
    const jc = align(i) === "left" ? "" : `<w:jc w:val="${align(i) === "center" ? "center" : "right"}"/>`;
    const runs = text ? runsXml(ctx, [{ text, bold }]) : "";
    return `<w:tc><w:tcPr><w:tcW w:w="${grid}" w:type="dxa"/></w:tcPr>${paragraph(ctx, `<w:spacing w:before="40" w:after="40"/>${jc}`, runs)}</w:tc>`;
  };
  const head = `<w:tr><w:trPr><w:tblHeader/>${trMark}</w:trPr>${b.columns.map((c, i) => cell(c, i, true)).join("")}</w:tr>`;
  const rows = b.rows.map((r) => `<w:tr>${trMark ? `<w:trPr>${ctx.track ? track(ctx.track, "ins") : ""}</w:trPr>` : ""}${b.columns.map((_, i) => cell(cellText(r[i] ?? null, ctx.lang), i, false)).join("")}</w:tr>`).join("");
  const caption = b.caption ? paragraph(ctx, hasStyle(ctx.pkg, ctx.docPart, "Caption") ? '<w:pStyle w:val="Caption"/><w:keepNext/>' : "<w:keepNext/>", runsXml(ctx, b.caption)) : "";
  return `${caption}<w:tbl>${tPr}<w:tblGrid>${b.columns.map(() => `<w:gridCol w:w="${grid}"/>`).join("")}</w:tblGrid>${head}${rows}</w:tbl>`;
}

/** WordprocessingML for blocks, in order. A table that ends the run of blocks gets an empty paragraph after it only when needed by the caller. */
export function blocksXml(ctx: BlockContext, blocks: readonly DocumentBlock[]): string {
  const out: string[] = [];
  for (const b of blocks) {
    switch (b.kind) {
      case "heading":
        out.push(paragraph(ctx, `<w:pStyle w:val="${headingStyle(ctx, b.level)}"/>`, runsXml(ctx, b.text)));
        break;
      case "paragraph": {
        const jc = b.align ? `<w:jc w:val="${b.align === "justify" ? "both" : b.align}"/>` : "";
        out.push(paragraph(ctx, jc, runsXml(ctx, b.text)));
        break;
      }
      case "list": {
        const numId = listNumId(ctx, b.style === "bullet" ? "bullet" : "number");
        const pStyle = hasStyle(ctx.pkg, ctx.docPart, "ListParagraph") ? '<w:pStyle w:val="ListParagraph"/>' : "";
        for (const item of b.items) {
          const it = typeof item === "string" || Array.isArray(item) ? { text: item, level: 0 } : item;
          out.push(paragraph(ctx, `${pStyle}<w:numPr><w:ilvl w:val="${it.level ?? 0}"/><w:numId w:val="${numId}"/></w:numPr>`, runsXml(ctx, it.text)));
        }
        break;
      }
      case "table":
        out.push(table(ctx, b));
        break;
      case "pageBreak":
        out.push(paragraph(ctx, "", ctx.track ? `<w:ins w:id="${ctx.track.nextId()}" w:author="${escapeAttr(ctx.track.author)}" w:date="${ctx.track.date}"><w:r><w:br w:type="page"/></w:r></w:ins>` : '<w:r><w:br w:type="page"/></w:r>'));
        break;
    }
  }
  return out.join("");
}

/** Text width of the last section in twips (page width less margins); 9026 (A4, 2.54 cm margins) when unknown. */
export function textWidth(xml: string): number {
  const root = parseXml(xml);
  const body = path(root, "document", "body");
  const sect = body && kid(body, "sectPr");
  const pgSz = sect && kid(sect, "pgSz");
  const pgMar = sect && kid(sect, "pgMar");
  const w = pgSz ? Number(attr(xml, pgSz, "w:w")) : NaN;
  const l = pgMar ? Number(attr(xml, pgMar, "w:left") ?? 1440) : 1440;
  const r = pgMar ? Number(attr(xml, pgMar, "w:right") ?? 1440) : 1440;
  const width = w - l - r;
  return Number.isFinite(width) && width > 2000 ? width : 9026;
}

/** The document's default language (`w:docDefaults` run properties), e.g. en-US. */
export function documentLang(pkg: OfficePackage, docPart: string): string {
  const part = pkg.related(docPart, "styles")[0]?.name;
  const xml = part ? pkg.text(part) : null;
  const m = xml && /<w:docDefaults>[\s\S]*?<w:lang\b[^>]*\bw:val="([^"]+)"/.exec(xml);
  try {
    return m ? new Intl.Locale(m[1]!).toString() : "en-US";
  } catch {
    return "en-US";
  }
}

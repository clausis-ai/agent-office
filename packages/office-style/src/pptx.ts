import { relationships, relsPathOf, type ZipArchive } from "@vatsonai/office-read";
import type { DeckLook, TextStyle, Theme } from "./profile";
import { drawingColor, readClrMap } from "./theme";
import type { WritingSample } from "./writing";
import { attr, attrOf, decodeXml, element, elements, openTag, round } from "./xml";

// PowerPoint: slide size, the first master's background, text colour and
// title/body text styles, every layout with its placeholders (geometry in
// inches, inherited from the master when the layout has none), the colours
// the charts use, and the slide text split into titles, paragraphs and bullets.

const EMU_PER_IN = 914400;

const RELS = {
  slideMaster: "/slideMaster",
  slideLayout: "/slideLayout",
  slide: "/slide",
};

export interface PptxPlaceholder {
  type: string;
  idx: number | null;
  name: string | null;
  /** EMU */
  box: { x: number; y: number; w: number; h: number } | null;
}

export interface PptxLayout {
  part: string;
  name: string | null;
  type: string | null;
  placeholders: PptxPlaceholder[];
  ownBackground: boolean;
}

/** Placeholders of a master, layout or slide part (geometry in EMU). */
export function placeholders(xml: string): PptxPlaceholder[] {
  const out: PptxPlaceholder[] = [];
  for (const sp of elements(xml, "p:sp")) {
    const ph = openTag(sp, "p:ph");
    if (!ph) continue;
    const off = openTag(element(sp, "a:xfrm"), "a:off");
    const ext = openTag(element(sp, "a:xfrm"), "a:ext");
    const idx = attr(ph, "idx");
    out.push({
      type: attr(ph, "type") ?? "obj",
      idx: idx === undefined ? null : Number(idx),
      name: attrOf(sp, "p:cNvPr", "name") ?? null,
      box: off && ext ? { x: Number(attr(off, "x")), y: Number(attr(off, "y")), w: Number(attr(ext, "cx")), h: Number(attr(ext, "cy")) } : null,
    });
  }
  return out;
}

/** Master placeholder kind a layout placeholder inherits from. */
export const masterKind = (type: string) => (type === "ctrTitle" || type === "title" ? "title" : type === "dt" || type === "ftr" || type === "sldNum" ? type : "body");

export interface PptxMaster {
  part: string;
  xml: string;
  clrMap: Record<string, string>;
  layouts: PptxLayout[];
}

/** The first slide master and its layouts, in the master's order. */
export function readMaster(zip: ZipArchive): PptxMaster | null {
  const presRels = relationships(zip.text("ppt/_rels/presentation.xml.rels"), "ppt/presentation.xml");
  const masterPart = [...presRels.values()].find((r) => r.type.endsWith(RELS.slideMaster))?.target;
  const xml = masterPart ? zip.text(masterPart) : null;
  if (!masterPart || !xml) return null;
  const rels = relationships(zip.text(relsPathOf(masterPart)), masterPart);
  const masterPh = placeholders(xml);
  const layouts: PptxLayout[] = [];
  const ids = elements(element(xml, "p:sldLayoutIdLst") ?? "", "p:sldLayoutId").map((t) => attr(t, "r:id") ?? "");
  const parts = ids.map((id) => rels.get(id)?.target).filter((p): p is string => !!p);
  for (const r of rels.values()) if (r.type.endsWith(RELS.slideLayout) && !parts.includes(r.target)) parts.push(r.target);
  for (const part of parts) {
    const lx = zip.text(part);
    if (!lx) continue;
    const phs = placeholders(lx).map((p) => (p.box ? p : { ...p, box: masterPh.find((m) => m.type === masterKind(p.type))?.box ?? null }));
    layouts.push({
      part,
      name: attrOf(lx, "p:cSld", "name") ?? null,
      type: attrOf(lx, "p:sldLayout", "type") ?? null,
      placeholders: phs,
      ownBackground: !!element(element(lx, "p:cSld"), "p:bg"),
    });
  }
  return { part: masterPart, xml, clrMap: readClrMap(xml), layouts };
}

/** The master background: kind and, for a solid fill or a background reference with a colour, the colour. */
export function masterBackground(masterXml: string, theme: Theme | null, clrMap: Record<string, string>): { kind: DeckLook["backgroundKind"]; color: string | null } {
  const bg = element(element(masterXml, "p:cSld"), "p:bg");
  if (!bg) return { kind: "none", color: null };
  const bgPr = element(bg, "p:bgPr");
  if (bgPr) {
    if (element(bgPr, "a:solidFill")) return { kind: "solid", color: drawingColor(element(bgPr, "a:solidFill"), theme, clrMap) };
    if (element(bgPr, "a:gradFill")) return { kind: "gradient", color: drawingColor(element(bgPr, "a:gradFill"), theme, clrMap) };
    if (element(bgPr, "a:blipFill")) return { kind: "picture", color: null };
    if (element(bgPr, "a:pattFill")) return { kind: "pattern", color: null };
    return { kind: "none", color: null };
  }
  const ref = element(bg, "p:bgRef");
  return ref ? { kind: "solid", color: drawingColor(ref, theme, clrMap) } : { kind: "none", color: null };
}

function masterTextStyle(masterXml: string, which: "p:titleStyle" | "p:bodyStyle", theme: Theme | null, clrMap: Record<string, string>): TextStyle | null {
  const style = element(element(masterXml, "p:txStyles"), which);
  const lvl = element(style, "a:lvl1pPr");
  if (!lvl) return null;
  const def = element(lvl, "a:defRPr");
  const typeface = attrOf(def, "a:latin", "typeface");
  const font = typeface === "+mj-lt" ? (theme?.fonts.major ?? null) : typeface === "+mn-lt" ? (theme?.fonts.minor ?? null) : (typeface ?? null);
  const sz = attr(openTag(def, "a:defRPr") ?? "", "sz");
  const b = attr(openTag(def, "a:defRPr") ?? "", "b");
  const i = attr(openTag(def, "a:defRPr") ?? "", "i");
  const cap = attr(openTag(def, "a:defRPr") ?? "", "cap");
  const before = attrOf(element(lvl, "a:spcBef"), "a:spcPts", "val");
  const after = attrOf(element(lvl, "a:spcAft"), "a:spcPts", "val");
  const line = attrOf(element(lvl, "a:lnSpc"), "a:spcPct", "val");
  return {
    id: which === "p:titleStyle" ? "title" : "body",
    name: null,
    role: which === "p:titleStyle" ? "title" : "body",
    font,
    sizePt: sz ? Number(sz) / 100 : null,
    bold: b === undefined ? null : b === "1" || b === "true",
    italic: i === undefined ? null : i === "1" || i === "true",
    allCaps: cap === undefined ? null : cap === "all",
    color: drawingColor(def, theme, clrMap),
    spaceBeforePt: before ? Number(before) / 100 : null,
    spaceAfterPt: after ? Number(after) / 100 : null,
    lineSpacing: line ? round(Number(line) / 100000, 2) : null,
  };
}

export function aspectName(w: number, h: number): string {
  const r = w / h;
  if (Math.abs(r - 16 / 9) < 0.02) return "16:9";
  if (Math.abs(r - 4 / 3) < 0.02) return "4:3";
  if (Math.abs(r - 16 / 10) < 0.02) return "16:10";
  return `${round(w, 2)}x${round(h, 2)} in`;
}

const inches = (emu: number) => round(emu / EMU_PER_IN, 2);

export interface PptxExtract {
  look: DeckLook;
  sample: WritingSample;
}

export function extractPptx(zip: ZipArchive, theme: Theme | null): PptxExtract {
  const pres = zip.text("ppt/presentation.xml") ?? "";
  const sz = openTag(pres, "p:sldSz");
  const cx = Number(attr(sz ?? "", "cx") ?? 12192000);
  const cy = Number(attr(sz ?? "", "cy") ?? 6858000);
  const master = readMaster(zip);
  const clrMap = master?.clrMap ?? {};
  const bg = master ? masterBackground(master.xml, theme, clrMap) : { kind: "none" as const, color: null };

  // Chart series colours, first use first.
  const chartColors: string[] = [];
  for (const part of zip.names.filter((n) => /^ppt\/charts\/chart\d+\.xml$/.test(n)).sort(byNumber)) {
    for (const ser of elements(zip.text(part) ?? "", "c:ser")) {
      const c = drawingColor(element(element(ser, "c:spPr"), "a:solidFill") ?? element(element(ser, "c:spPr"), "a:ln"), theme, clrMap);
      if (c && !chartColors.includes(c)) chartColors.push(c);
    }
  }

  // Slide text in show order.
  const presRels = relationships(zip.text("ppt/_rels/presentation.xml.rels"), "ppt/presentation.xml");
  const slideParts = elements(element(pres, "p:sldIdLst") ?? "", "p:sldId")
    .map((t) => presRels.get(attr(t, "r:id") ?? "")?.target)
    .filter((p): p is string => !!p);
  const headings: string[] = [];
  const paragraphs: string[] = [];
  const bullets: string[] = [];
  const other: string[] = [];
  const langCounts = new Map<string, number>();
  for (const part of slideParts) {
    const xml = zip.text(part) ?? "";
    for (const sp of elements(xml, "p:sp")) {
      const ph = openTag(sp, "p:ph");
      const type = ph ? (attr(ph, "type") ?? "obj") : null;
      if (type === "sldNum" || type === "dt" || type === "ftr") continue;
      for (const p of elements(element(sp, "p:txBody") ?? "", "a:p")) {
        const text = paraText(p);
        for (const m of p.matchAll(/<a:rPr\b[^>]*\slang="([^"]+)"/g)) langCounts.set(m[1]!, (langCounts.get(m[1]!) ?? 0) + text.length);
        if (!text) continue;
        if (type === "title" || type === "ctrTitle") headings.push(text);
        else if (type === "subTitle") paragraphs.push(text);
        else if (type !== null) (element(p, "a:buNone") ? paragraphs : bullets).push(text);
        else (element(p, "a:buChar") || element(p, "a:buAutoNum") ? bullets : paragraphs).push(text);
      }
    }
    for (const tc of elements(xml, "a:tc")) {
      const t = elements(tc, "a:p").map(paraText).join(" ").trim();
      if (t) other.push(t);
    }
  }

  const w = inches(cx);
  const h = inches(cy);
  return {
    look: {
      slideSize: { widthIn: w, heightIn: h, aspect: aspectName(cx / EMU_PER_IN, cy / EMU_PER_IN) },
      background: bg.color,
      backgroundKind: bg.kind,
      text: drawingColor('<a:schemeClr val="tx1"/>', theme, clrMap),
      title: master ? masterTextStyle(master.xml, "p:titleStyle", theme, clrMap) : null,
      body: master ? masterTextStyle(master.xml, "p:bodyStyle", theme, clrMap) : null,
      layouts: (master?.layouts ?? []).map((l) => ({
        name: l.name,
        type: l.type,
        ownBackground: l.ownBackground,
        placeholders: l.placeholders.map((p) => ({
          type: p.type,
          idx: p.idx,
          name: p.name,
          box: p.box ? { x: inches(p.box.x), y: inches(p.box.y), w: inches(p.box.w), h: inches(p.box.h) } : null,
        })),
      })),
      chartColors: chartColors.slice(0, 8),
    },
    sample: { headings, paragraphs, bullets, other, declaredLangs: [...langCounts].sort((a, b) => b[1] - a[1]).map(([l]) => l) },
  };
}

function paraText(p: string): string {
  let out = "";
  for (const m of p.matchAll(/<a:t>([^<]*)<\/a:t>|<a:t\s[^>]*>([^<]*)<\/a:t>|<a:br\b[^>]*\/>/g)) out += m[0].startsWith("<a:br") ? " " : decodeXml(m[1] ?? m[2] ?? "");
  return out.replace(/\s+/g, " ").trim();
}

export const byNumber = (a: string, b: string) => Number(/(\d+)\.\w+$/.exec(a)?.[1] ?? 0) - Number(/(\d+)\.\w+$/.exec(b)?.[1] ?? 0);

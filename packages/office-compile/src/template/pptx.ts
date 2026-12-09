import { openZip } from "@vatsonai/office-read";
import type { DeckSpec, DeckTheme, SlideKind } from "@vatsonai/office-spec";
import { drawingColor, masterBackground, type PptxLayout, readMaster, readTheme } from "@vatsonai/office-style";
import { contrastRatio, geometry, luminance, mix, textOn } from "../pptx/layout";
import { copyPart, Package, type Rel } from "./package";
import { mainPart, setCoreProperties, setMainContentType } from "./shared";
import type { TemplateNote } from "./docx";

// PowerPoint template inheritance. The output starts as the template package:
// theme, slide master, layouts, table styles and slide size stay. The
// template's own slides are removed (with their notes, charts and media), and
// each compiled slide is moved in on a template layout:
//
// - Layout by slide kind: title and closing slides on the title layout
//   (type "title", or a layout with a centred title), section slides on the
//   section header layout ("secHead"), two-column slides on a two-content
//   layout ("twoObj" or two body placeholders), every other kind on the title
//   and content layout ("obj", else one title and one body placeholder, else
//   "titleOnly"), matched by layout type first, then placeholder types, then
//   names (title, section, two, content).
// - Placeholders: the slide title, the cover title and subtitle, the section
//   title and subtitle and a bullets slide's list become the layout's own
//   placeholders, so position, font, size, colour and bullet glyphs come from
//   the template. Slide numbers and the footer use the layout's placeholders.
// - Everything else (charts, tables, stats, timelines, images, columns) keeps
//   our layout, scaled to the template's slide size and mapped from our body
//   area into the layout's body placeholder. Their colours and fonts come
//   from the template theme through `deckThemeFromTemplate`, which the build
//   applies to the spec before compiling.
//
// Not inherited: the template's slides, its picture placeholders' prompts,
// custom shows and slide sections (they named removed slides).

const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const EMU = 914400;

/** The deck theme a template implies: its fonts, the master's background and text colour, its accents. */
export function deckThemeFromTemplate(template: Uint8Array, fallback: DeckTheme): { theme: DeckTheme; aspect: "16:9" | "4:3" } {
  const zip = openZip(template);
  const themePart = zip.names.filter((n) => /^ppt\/theme\/theme\d+\.xml$/.test(n)).sort()[0];
  const master = readMaster(zip);
  // The master's own theme, when its rels name one.
  const masterTheme = master ? /Target="[^"]*?(theme\d+\.xml)"/.exec(zip.text(master.part.replace(/([^/]+)$/, "_rels/$1.rels")) ?? "")?.[1] : undefined;
  const theme = readTheme(zip.text(masterTheme ? `ppt/theme/${masterTheme}` : (themePart ?? "ppt/theme/theme1.xml")));
  const pres = zip.text("ppt/presentation.xml") ?? "";
  const cx = Number(/<p:sldSz\b[^>]*\bcx="(\d+)"/.exec(pres)?.[1] ?? 12192000);
  const cy = Number(/<p:sldSz\b[^>]*\bcy="(\d+)"/.exec(pres)?.[1] ?? 6858000);
  const aspect = cx / cy >= 1.5 ? "16:9" : "4:3";
  const clrMap = master?.clrMap ?? {};
  const bg = master ? masterBackground(master.xml, theme, clrMap) : { kind: "none" as const, color: null };
  const c = fallback.colors;
  const paper = bg.color ?? drawingColor('<a:schemeClr val="bg1"/>', theme, clrMap) ?? c.paper;
  let ink = drawingColor('<a:schemeClr val="tx1"/>', theme, clrMap) ?? c.ink;
  if (contrastRatio(ink, paper) < 4.5) ink = textOn(paper);
  const tx2 = drawingColor('<a:schemeClr val="tx2"/>', theme, clrMap);
  const muted = tx2 && contrastRatio(tx2, paper) >= 3 ? tx2 : mix(ink, paper, 0.4);
  return {
    aspect,
    theme: {
      headFont: theme?.fonts.major ?? fallback.headFont,
      bodyFont: theme?.fonts.minor ?? fallback.bodyFont,
      colors: {
        ink,
        paper,
        accent: theme?.colors.accent1 ?? c.accent,
        accent2: theme?.colors.accent2 ?? c.accent2,
        muted,
      },
    },
  };
}

type Role = "cover" | "section" | "two" | "content";

const roleOf = (kind: SlideKind): Role => (kind === "title" || kind === "closing" ? "cover" : kind === "section" ? "section" : kind === "twoColumn" ? "two" : "content");

const isBody = (t: string) => t === "body" || t === "obj";

function score(l: PptxLayout, role: Role): number {
  const types = l.placeholders.map((p) => p.type);
  const bodies = types.filter(isBody).length;
  const title = types.includes("title") || types.includes("ctrTitle");
  const name = (l.name ?? "").toLowerCase();
  switch (role) {
    case "cover":
      return (l.type === "title" ? 100 : 0) + (types.includes("ctrTitle") ? 60 : 0) + (types.includes("subTitle") ? 20 : 0) + (/title slide|cover|title$/.test(name) ? 10 : 0);
    case "section":
      return (l.type === "secHead" ? 100 : 0) + (/section|divider|chapter/.test(name) ? 60 : 0) + (title && bodies <= 1 ? 5 : 0);
    case "two":
      return (l.type === "twoObj" || l.type === "twoTxTwoObj" ? 100 : 0) + (bodies >= 2 && title ? 60 : 0) + (/two|comparison|2/.test(name) ? 10 : 0) + (bodies === 1 && title ? 5 : 0);
    case "content":
      return (l.type === "obj" ? 100 : l.type === "tx" ? 90 : 0) + (title && bodies === 1 ? 60 : 0) + (/content|text|body/.test(name) ? 10 : 0) + (l.type === "titleOnly" ? 30 : 0) + (title ? 5 : 0);
  }
}

/** The best template layout for a slide role (ties go to the earlier layout). */
export function pickLayout(layouts: readonly PptxLayout[], kind: SlideKind): PptxLayout | null {
  const role = roleOf(kind);
  let best: PptxLayout | null = null;
  let bestScore = -1;
  for (const l of layouts) {
    const s = score(l, role);
    if (s > bestScore) {
      best = l;
      bestScore = s;
    }
  }
  return best;
}

const phTag = (p: { type: string; idx: number | null }) => {
  const type = p.type === "obj" ? "" : ` type="${p.type}"`;
  const idx = p.idx !== null && p.type !== "title" && p.type !== "ctrTitle" ? ` idx="${p.idx}"` : "";
  return `<p:ph${type}${idx}/>`;
};

/** A text shape turned into a layout placeholder: no position, no direct text formatting. */
function asPlaceholder(sp: string, ph: string, bullets = false): string {
  let out = sp
    .replace(/<p:nvPr\s*\/>|<p:nvPr>[\s\S]*?<\/p:nvPr>/, () => `<p:nvPr>${ph}</p:nvPr>`)
    .replace(/<p:cNvSpPr\s*\/>|<p:cNvSpPr>[\s\S]*?<\/p:cNvSpPr>/, '<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>')
    .replace(/<p:spPr\s*\/>|<p:spPr>[\s\S]*?<\/p:spPr>/, "<p:spPr/>")
    .replace(/<a:bodyPr\b[^>]*\/>|<a:bodyPr\b[^>]*>[\s\S]*?<\/a:bodyPr>/, "<a:bodyPr><a:normAutofit/></a:bodyPr>")
    .replace(/<a:(rPr|endParaRPr)\b([^>]*?)(\/>|>[\s\S]*?<\/a:\1>)/g, (_m, name: string, attrs: string) => `<a:${name}${attrs.replace(/\s(?:sz|b|i|dirty)="[^"]*"/g, "")}/>`);
  out = out.replace(/<a:pPr\b([^>]*?)(\/>|>[\s\S]*?<\/a:pPr>)/g, (_m, attrs: string) => {
    if (!bullets) return "";
    // Our bullet indent: 18 pt at level 0, then 0.4 in per level.
    const marL = Number(/marL="(\d+)"/.exec(attrs)?.[1] ?? 0);
    const lvl = Math.max(0, Math.min(2, Math.round((marL - 228600) / (0.4 * EMU))));
    return lvl > 0 ? `<a:pPr lvl="${lvl}"/>` : "";
  });
  return out;
}

const SHAPE = /<p:(sp|graphicFrame|pic|cxnSp)>[\s\S]*?<\/p:\1>/g;

/** Every position and size in a slide part scaled; font sizes and insets scaled with them. */
function scaleSlide(xml: string, sx: number, sy: number, sf: number): string {
  const r = (n: string, k: number) => String(Math.round(Number(n) * k));
  return xml
    .replace(/<a:(off|chOff)\b([^>]*?)\bx="(-?\d+)"([^>]*?)\by="(-?\d+)"/g, (_m, t: string, a: string, x: string, b: string, y: string) => `<a:${t}${a}x="${r(x, sx)}"${b}y="${r(y, sy)}"`)
    .replace(/<a:(ext|chExt)\b([^>]*?)\bcx="(\d+)"([^>]*?)\bcy="(\d+)"/g, (_m, t: string, a: string, x: string, b: string, y: string) => `<a:${t}${a}cx="${r(x, sx)}"${b}cy="${r(y, sy)}"`)
    .replace(/(<a:(?:rPr|defRPr|endParaRPr)\b[^>]*?\bsz=")(\d+)"/g, (_m, head: string, v: string) => `${head}${Math.max(600, Math.round((Number(v) * sf) / 50) * 50)}"`)
    .replace(/\b([lr]Ins)="(\d+)"/g, (_m, k: string, v: string) => `${k}="${r(v, sx)}"`)
    .replace(/\b([tb]Ins)="(\d+)"/g, (_m, k: string, v: string) => `${k}="${r(v, sy)}"`)
    .replace(/<a:gridCol w="(\d+)"/g, (_m, v: string) => `<a:gridCol w="${r(v, sx)}"`)
    .replace(/<a:tr h="(\d+)"/g, (_m, v: string) => `<a:tr h="${r(v, sy)}"`)
    .replace(/(<a:pPr\b[^>]*?\b(?:marL|indent)=")(-?\d+)"/g, (_m, head: string, v: string) => `${head}${r(v, sx)}"`);
}

/** Moves and resizes a shape's own box from rectangle `from` into rectangle `to`. */
function mapShape(shape: string, from: Box, to: Box): string {
  const kx = to.w / from.w;
  const ky = to.h / from.h;
  let done = false;
  return shape.replace(/<a:off x="(-?\d+)" y="(-?\d+)"\/>\s*<a:ext cx="(\d+)" cy="(\d+)"\/>/, (m, x: string, y: string, cx: string, cy: string) => {
    if (done) return m;
    done = true;
    const nx = Math.round(to.x + (Number(x) - from.x) * kx);
    const ny = Math.round(to.y + (Number(y) - from.y) * ky);
    return `<a:off x="${nx}" y="${ny}"/><a:ext cx="${Math.round(Number(cx) * kx)}" cy="${Math.round(Number(cy) * ky)}"/>`;
  });
}

interface Box {
  x: number;
  y: number;
  w: number;
  h: number;
}

const union = (boxes: readonly Box[]): Box | null => {
  if (boxes.length === 0) return null;
  const x = Math.min(...boxes.map((b) => b.x));
  const y = Math.min(...boxes.map((b) => b.y));
  const r = Math.max(...boxes.map((b) => b.x + b.w));
  const bottom = Math.max(...boxes.map((b) => b.y + b.h));
  return { x, y, w: r - x, h: bottom - y };
};

const hasText = (shape: string) => /<a:t>[^<]/.test(shape) || /<a:t\s[^>]*>[^<]/.test(shape);
const isPlaceholderShape = (shape: string) => /<p:ph\b/.test(shape);

export async function applyPptxTemplate(ours: Uint8Array, template: Uint8Array, spec: DeckSpec): Promise<{ bytes: Uint8Array; notes: TemplateNote[] }> {
  const notes: TemplateNote[] = [];
  const tpl = await Package.load(template);
  const src = await Package.load(ours, false);
  const master = readMaster(openZip(template));
  if (!master || master.layouts.length === 0) throw new Error("The template has no slide master with layouts");
  const presPart = (await mainPart(tpl)) ?? "ppt/presentation.xml";
  let pres = (await tpl.text(presPart))!;
  const ourPres = (await src.text("ppt/presentation.xml"))!;

  // Sizes.
  const size = (xml: string) => ({ cx: Number(/<p:sldSz\b[^>]*\bcx="(\d+)"/.exec(xml)?.[1]), cy: Number(/<p:sldSz\b[^>]*\bcy="(\d+)"/.exec(xml)?.[1]) });
  const T = size(pres);
  const O = size(ourPres);
  const sx = T.cx / O.cx;
  const sy = T.cy / O.cy;
  const sf = Math.min(sx, sy);
  const g = geometry(spec.aspect);
  const footerBox: Box = { x: g.mx * EMU * sx, y: g.footerY * EMU * sy, w: (g.cw - 1) * EMU * sx, h: 0.3 * EMU * sy };
  const { backgroundOf, text: templateText } = layoutBackgrounds(template, master);
  const ourBody: Box = { x: g.mx * EMU * sx, y: g.bodyY * EMU * sy, w: g.cw * EMU * sx, h: (g.bodyBottom - g.bodyY) * EMU * sy };

  // The spec's footer replaces footer text the template's master and layouts draw as plain text.
  if (spec.footer) {
    for (const part of [master.part, ...master.layouts.map((l) => l.part)]) {
      const xml = await tpl.text(part);
      if (xml) tpl.set(part, withoutStaticFooter(xml, T.cy));
    }
  }

  // Remove the template's slides.
  const presRels = await tpl.rels(presPart);
  const SLIDE = `${REL}/slide`;
  tpl.setRels(presPart, presRels.filter((r) => r.type !== SLIDE));
  for (const r of presRels.filter((x) => x.type === SLIDE)) tpl.remove(r.target);
  pres = pres
    .replace(/<p:sldIdLst>[\s\S]*?<\/p:sldIdLst>|<p:sldIdLst\s*\/>/, "")
    .replace(/<p:custShowLst>[\s\S]*?<\/p:custShowLst>/, "")
    .replace(/<p:ext\b[^>]*>\s*<p14:sectionLst[\s\S]*?<\/p14:sectionLst>\s*<\/p:ext>/, "");
  await tpl.collectGarbage();

  // Notes master: the template's, else ours (with its theme).
  const tplNotesMaster = (await tpl.rels(presPart)).find((r) => r.type === `${REL}/notesMaster`)?.target ?? null;
  const names = new Map<string, string>();
  const layoutFor = new Map<string, PptxLayout>();
  let notesMaster = tplNotesMaster;
  const redirect = (r: Rel): string | null | undefined => {
    if (r.type === `${REL}/slideLayout`) return "";
    if (r.type === `${REL}/notesMaster` && notesMaster) return notesMaster;
    return undefined;
  };

  // Our slides, in order.
  const ourRels = await src.rels("ppt/presentation.xml");
  const ourSlides = [...ourPres.matchAll(/<p:sldId\b[^>]*r:id="([^"]+)"/g)].map((m) => ourRels.find((r) => r.id === m[1])!.target);
  const newSlides: string[] = [];
  for (const [i, part] of ourSlides.entries()) {
    const slideSpec = spec.slides[i]!;
    const layout = pickLayout(master.layouts, slideSpec.kind)!;
    layoutFor.set(part, layout);
    const target = await copyPart(src, tpl, part, (r) => {
      const to = redirect(r);
      return to === "" ? layout.part : to;
    }, names);
    if (!notesMaster) {
      // copyPart copied our notes master with the first notes slide; later slides point at the same copy.
      const copied = [...names.entries()].find(([from]) => /notesMasters\/notesMaster\d+\.xml$/.test(from))?.[1];
      if (copied) notesMaster = copied;
    }
    newSlides.push(target);
    tpl.set(target, transformSlide((await tpl.text(target))!, slideSpec.kind, layout, { sx, sy, sf, ourBody, footerBox, spec, background: backgroundOf(layout), templateText }));
  }
  if (!tplNotesMaster && notesMaster) {
    const id = await tpl.freeRelId(presPart);
    tpl.setRels(presPart, [...(await tpl.rels(presPart)), { id, type: `${REL}/notesMaster`, target: notesMaster, external: false }]);
    pres = pres.replace(/<p:notesMasterIdLst>[\s\S]*?<\/p:notesMasterIdLst>/, "").replace(/(<\/p:sldMasterIdLst>)/, (_m: string, g1: string) => `${g1}<p:notesMasterIdLst><p:notesMasterId r:id="${id}"/></p:notesMasterIdLst>`);
  }

  // The new slide list.
  const rels = await tpl.rels(presPart);
  const ids: string[] = [];
  for (const [i, part] of newSlides.entries()) {
    let n = 1;
    while (rels.some((r) => r.id === `rIdS${n}`)) n++;
    const id = `rIdS${n}`;
    rels.push({ id, type: SLIDE, target: part, external: false });
    ids.push(`<p:sldId id="${256 + i}" r:id="${id}"/>`);
  }
  tpl.setRels(presPart, rels);
  const list = `<p:sldIdLst>${ids.join("")}</p:sldIdLst>`;
  pres = /<\/p:handoutMasterIdLst>/.test(pres)
    ? pres.replace("</p:handoutMasterIdLst>", () => `</p:handoutMasterIdLst>${list}`)
    : /<\/p:notesMasterIdLst>/.test(pres)
      ? pres.replace("</p:notesMasterIdLst>", () => `</p:notesMasterIdLst>${list}`)
      : pres.replace("</p:sldMasterIdLst>", () => `</p:sldMasterIdLst>${list}`);
  tpl.set(presPart, pres);

  const used = [...new Set([...layoutFor.values()].map((l) => l.name ?? l.part))];
  notes.push({ message: `Layouts used: ${used.join(", ")}.` });
  if (Math.abs(sx - sy) > 0.02) notes.push({ message: "The template's slide size has another shape than the deck's; slides were stretched to fit." });

  await setMainContentType(tpl, presPart, "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml");
  await setCoreProperties(tpl, spec.title, spec.lang);
  await tpl.collectGarbage();
  return { bytes: await tpl.write(), notes };
}

interface Fit {
  sx: number;
  sy: number;
  sf: number;
  ourBody: Box;
  /** Where our footer sits, scaled to the template: used when a layout has no footer placeholder. */
  footerBox: Box;
  spec: DeckSpec;
  /** The layout's background colour, when the template says it (own or the master's). */
  background: string | null;
  /** The template's main text colour (tx1), when it says it. */
  templateText: string | null;
}

/** Background colour of each layout: its own fill, else the master's; null when it is a picture or unknown. */
function layoutBackgrounds(template: Uint8Array, master: NonNullable<ReturnType<typeof readMaster>>): { backgroundOf: (layout: PptxLayout) => string | null; text: string | null } {
  const zip = openZip(template);
  const themeName = /Target="[^"]*?(theme\d+\.xml)"/.exec(zip.text(master.part.replace(/([^/]+)$/, "_rels/$1.rels")) ?? "")?.[1];
  const theme = readTheme(zip.text(themeName ? `ppt/theme/${themeName}` : "ppt/theme/theme1.xml"));
  const clrMap = master.clrMap ?? {};
  const masterBg = masterBackground(master.xml, theme, clrMap).color;
  return {
    backgroundOf: (layout) => {
      if (!layout.ownBackground) return masterBg;
      const xml = zip.text(layout.part);
      return xml ? masterBackground(xml, theme, clrMap).color : masterBg;
    },
    text: drawingColor('<a:schemeClr val="tx1"/>', theme, clrMap),
  };
}

/** Plain text shapes (no placeholder) in the bottom tenth of a master or layout: the template's own footer line. */
export function withoutStaticFooter(xml: string, slideHeight: number): string {
  return xml.replace(/<p:sp>[\s\S]*?<\/p:sp>/g, (sp) => {
    if (isPlaceholderShape(sp) || !hasText(sp) || /<a:fld\b/.test(sp)) return sp;
    const y = Number(/<a:off\b[^>]*\by="(-?\d+)"/.exec(sp)?.[1] ?? Number.NaN);
    return Number.isFinite(y) && y >= slideHeight * 0.9 ? "" : sp;
  });
}

/** Every run in a slide part given one colour (cover and section text on a dark layout). */
function colourRuns(xml: string, hex: string): string {
  const fill = `<a:solidFill><a:srgbClr val="${hex}"/></a:solidFill>`;
  return xml.replace(/<a:(rPr|endParaRPr)\b([^>]*?)(\/>|>([\s\S]*?)<\/a:\1>)/g, (_m, name: string, attrs: string, _end: string, inner: string | undefined) => {
    const rest = (inner ?? "").replace(/<a:(?:solidFill|gradFill|noFill)\b[\s\S]*?<\/a:(?:solidFill|gradFill)>|<a:noFill\/>/g, "");
    return `<a:${name}${attrs}>${fill}${rest}</a:${name}>`;
  });
}

function transformSlide(xml: string, kind: SlideKind, layout: PptxLayout, fit: Fit): string {
  const role = roleOf(kind);
  const ph = (types: string[]) => layout.placeholders.find((p) => types.includes(p.type)) ?? null;
  const titlePh = ph(role === "cover" ? ["ctrTitle", "title"] : ["title", "ctrTitle"]);
  const bodies = layout.placeholders.filter((p) => isBody(p.type));
  const subPh = ph(["subTitle"]) ?? bodies[0] ?? null;
  const numPh = ph(["sldNum"]);
  const ftrPh = ph(["ftr"]);

  let out = xml.replace(/<p:bg>[\s\S]*?<\/p:bg>/, "");
  let textSeen = 0;
  out = out.replace(SHAPE, (shape) => {
    // Slide number: the layout's placeholder, or none.
    if (/<p:ph\b[^>]*type="sldNum"/.test(shape)) {
      // No slide-number placeholder in the layout: keep ours as a plain text box with its field.
      if (!numPh) return shape.replace(/<p:ph\b[^>]*\/>/, "").replace(/<p:cNvSpPr\s*\/>|<p:cNvSpPr>[\s\S]*?<\/p:cNvSpPr>/, '<p:cNvSpPr txBox="1"/>');
      // The layout's box written out (in our units: the slide is scaled next): a placeholder that only
      // inherits its place is not drawn by every reader when the layout's idx is the "none" value.
      const box = numPh.box;
      const spPr = box
        ? `<p:spPr><a:xfrm><a:off x="${Math.round(box.x / fit.sx)}" y="${Math.round(box.y / fit.sy)}"/><a:ext cx="${Math.round(box.w / fit.sx)}" cy="${Math.round(box.h / fit.sy)}"/></a:xfrm></p:spPr>`
        : "<p:spPr/>";
      return shape.replace(/<p:ph\b[^>]*\/>/, () => `<p:ph type="sldNum" sz="quarter" idx="${numPh.idx ?? 12}"/>`).replace(/<p:spPr\s*\/>|<p:spPr>[\s\S]*?<\/p:spPr>/, () => spPr).replace(/<a:lstStyle>[\s\S]*?<\/a:lstStyle>/, "<a:lstStyle/>");
    }
    // Content slide title.
    if (/<p:ph\b[^>]*type="title"/.test(shape)) {
      // The cover's title is a placeholder too: it is the first text, so the subtitle stays second.
      if (role === "cover" || role === "section") textSeen++;
      return titlePh ? asPlaceholder(shape, phTag(titlePh)) : shape;
    }
    if (role === "cover" || role === "section") {
      if (!hasText(shape)) return /<p:sp>/.test(shape) && !isPlaceholderShape(shape) ? "" : shape; // decorative rules
      textSeen++;
      if (textSeen === 1 && titlePh) return asPlaceholder(shape, phTag(titlePh));
      if (textSeen === 2 && subPh) return asPlaceholder(shape, phTag(subPh));
      // No placeholder left for it: it keeps its own box and colours (fixed below on a dark layout).
      return shape;
    }
    if (kind === "bullets" && bodies[0] && !isPlaceholderShape(shape) && /<a:buChar\b/.test(shape)) return asPlaceholder(shape, phTag(bodies[0]), true);
    return shape;
  });

  out = scaleSlide(out, fit.sx, fit.sy, fit.sf);

  // Body shapes from our body area into the layout's.
  const target = union(bodies.map((b) => b.box).filter((b): b is Box => !!b));
  if (target && role !== "cover" && role !== "section") {
    out = out.replace(SHAPE, (shape) => (isPlaceholderShape(shape) ? shape : mapShape(shape, fit.ourBody, target)));
    const k = Math.min(1, target.w / fit.ourBody.w, target.h / fit.ourBody.h);
    if (k < 0.97) out = scaleFonts(out, k);
  }

  // Cover and section text on a dark layout whose text colour would not show on it: light text.
  if ((role === "cover" || role === "section") && fit.background && luminance(fit.background) < 0.18 && (!fit.templateText || contrastRatio(fit.templateText, fit.background) < 3)) {
    out = out.replace(SHAPE, (shape) => (hasText(shape) ? colourRuns(shape, textOn(fit.background!)) : shape));
  }

  // The footer as plain text where the layout has no footer placeholder.
  if (fit.spec.footer && !ftrPh && role !== "cover") {
    const nextId = Math.max(1, ...[...out.matchAll(/<p:cNvPr\b[^>]*\bid="(\d+)"/g)].map((m) => Number(m[1]))) + 1;
    const b = fit.footerBox;
    const colour = fit.background ? mix(textOn(fit.background), fit.background, 0.4) : "6B7280";
    const footer = `<p:sp><p:nvSpPr><p:cNvPr id="${nextId}" name="Footer"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${Math.round(b.x)}" y="${Math.round(b.y)}"/><a:ext cx="${Math.round(b.w)}" cy="${Math.round(b.h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="none" lIns="0" tIns="0" rIns="0" bIns="0" anchor="ctr"/><a:lstStyle/><a:p><a:r><a:rPr lang="${fit.spec.lang}" sz="${Math.max(800, Math.round(1000 * fit.sf / 50) * 50)}"><a:solidFill><a:srgbClr val="${colour}"/></a:solidFill><a:latin typeface="+mn-lt"/></a:rPr><a:t>${escapeXml(fit.spec.footer)}</a:t></a:r></a:p></p:txBody></p:sp>`;
    out = out.replace("</p:spTree>", () => `${footer}</p:spTree>`);
  }

  // Footer text on the layout's footer placeholder.
  if (fit.spec.footer && ftrPh) {
    const nextId = Math.max(1, ...[...out.matchAll(/<p:cNvPr\b[^>]*\bid="(\d+)"/g)].map((m) => Number(m[1]))) + 1;
    const footer = `<p:sp><p:nvSpPr><p:cNvPr id="${nextId}" name="Footer Placeholder"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="ftr" sz="quarter" idx="${ftrPh.idx ?? 11}"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="${fit.spec.lang}"><a:latin typeface="+mn-lt"/></a:rPr><a:t>${escapeXml(fit.spec.footer)}</a:t></a:r></a:p></p:txBody></p:sp>`;
    out = out.replace("</p:spTree>", () => `${footer}</p:spTree>`);
  }
  return out;
}

function scaleFonts(xml: string, k: number): string {
  return xml.replace(SHAPE, (shape) =>
    isPlaceholderShape(shape) ? shape : shape.replace(/(<a:(?:rPr|defRPr|endParaRPr)\b[^>]*?\bsz=")(\d+)"/g, (_m, head: string, v: string) => `${head}${Math.max(800, Math.round((Number(v) * k) / 50) * 50)}"`),
  );
}

const escapeXml = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");

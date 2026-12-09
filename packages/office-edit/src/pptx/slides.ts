import { compileDeck } from "@vatsonai/office-compile";
import { DeckSpecSchema, PALETTE, showPlaceholders, type SlideSpec } from "@vatsonai/office-spec";
import { EditError, nearest, norm } from "../errors";
import { copyTree, OfficePackage } from "../package";
import { applySplices, attr, descendants, escapeAttr, escapeText, kid, kids, parseXml, path, startTag, withAttr, type Splice, type XmlNode } from "../xml";
import { CT, Deck, REL, slideIdList, slideIdNodes, type SlideInfo } from "./deck";

// Slide-level ops: add a slide from a DeckSpec slide kind on one of the
// deck's own layouts (its placeholders carry the deck's fonts, sizes and
// positions), delete a slide with the parts only it used, move a slide.

const NS_P = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';

interface Box {
  x: number;
  y: number;
  w: number;
  h: number;
}

interface LayoutPh {
  type: string;
  idx?: string;
  box?: Box;
}

function xfrmBox(xml: string, sp: XmlNode): Box | undefined {
  const off = path(sp, "spPr", "xfrm", "off");
  const ext = path(sp, "spPr", "xfrm", "ext");
  if (!off || !ext) return undefined;
  return { x: Number(attr(xml, off, "x")), y: Number(attr(xml, off, "y")), w: Number(attr(xml, ext, "cx")), h: Number(attr(xml, ext, "cy")) };
}

function placeholders(pkg: OfficePackage, part: string): LayoutPh[] {
  const xml = pkg.need(part);
  return descendants(parseXml(xml), "sp").flatMap((sp) => {
    const ph = path(sp, "nvSpPr", "nvPr", "ph");
    if (!ph) return [];
    return [{ type: attr(xml, ph, "type") ?? "body", idx: attr(xml, ph, "idx"), box: xfrmBox(xml, sp) }];
  });
}

/** Layout types that suit a slide kind, best first. */
const LAYOUT_FOR: Record<SlideSpec["kind"], string[]> = {
  title: ["title", "ctrTitle"],
  closing: ["title", "titleOnly", "obj"],
  section: ["secHead", "title"],
  bullets: ["obj", "tx", "titleOnly"],
  timeline: ["obj", "tx", "titleOnly"],
  twoColumn: ["twoObj", "twoTxTwoObj", "obj", "titleOnly"],
  table: ["titleOnly", "obj", "tbl"],
  chart: ["titleOnly", "obj", "chart"],
  stat: ["titleOnly", "obj"],
  imageText: ["picTx", "obj"],
  cards: ["obj", "tx", "titleOnly"],
  decision: ["obj", "tx", "titleOnly"],
  agenda: ["obj", "tx", "titleOnly"],
  comparison: ["titleOnly", "obj", "tbl"],
  kpis: ["titleOnly", "obj"],
  quote: ["obj", "tx", "titleOnly"],
};

/** The newer structured kinds go onto a template slide as a plain list: the template's own look, no compiler shapes. */
function structuredList(spec: SlideSpec): Para[] | undefined {
  const fields = (list: readonly { label: string; value: string }[] | undefined) => (list ?? []).map((f) => ({ text: `${f.label}: ${f.value}`, level: 1 }));
  switch (spec.kind) {
    case "cards":
      return spec.cards.flatMap((c) => [{ text: c.body ? `${c.title}: ${c.body}` : c.title, bold: true }, ...fields(c.fields)]);
    case "decision":
      return [{ text: spec.ask, bold: true }, ...fields(spec.fields).map((f) => ({ ...f, level: 0 }))];
    case "agenda":
      return spec.items.map((it, i) => ({ text: typeof it === "string" ? it : it.detail ? `${it.title}: ${it.detail}` : it.title, bold: i === spec.current }));
    case "comparison":
      return spec.rows.map((r) => ({ text: `${r.criterion}: ${spec.options.map((o, i) => `${o} ${r.values[i] === true ? "yes" : r.values[i] === false ? "no" : (r.values[i] ?? "-")}`).join(", ")}` }));
    case "kpis":
      return spec.items.map((k) => ({ text: `${k.value} ${k.label}${k.delta ? ` (${k.delta})` : ""}` }));
    case "quote":
      return [{ text: `"${spec.quote}"` }, ...(spec.attribution ? [{ text: [spec.attribution, spec.role].filter(Boolean).join(", "), level: 1 }] : [])];
    default:
      return undefined;
  }
}

/** Slide kinds that look like a cover: they may go on a cover layout, the others never do. */
const COVER_KINDS = new Set<SlideSpec["kind"]>(["title", "closing", "section"]);
const COVER_TYPES = new Set(["title", "ctrTitle", "secHead"]);

/** True for a layout a content slide must not take: a cover or section layout, or one with a dark background. */
function coverLike(deck: Deck, part: string, type: string): boolean {
  return COVER_TYPES.has(type) || isDark(backgroundRgb(deck.pkg, part)) || /cover|title slide|section/i.test(deck.layoutName(part));
}

/** Layout chosen by name, else by the slide kind, else the one the most slides use. */
function chooseLayout(deck: Deck, kind: SlideSpec["kind"], name: string | undefined): string {
  const layouts = deck.layouts();
  if (!layouts.length) throw new EditError("The deck has no slide layouts");
  if (name) {
    const hit = layouts.find((l) => norm(l.name) === norm(name));
    if (!hit) throw new EditError(`No layout named "${name}"`, nearest(name, layouts.map((l) => l.name)));
    return hit.part;
  }
  for (const type of LAYOUT_FOR[kind]) {
    const hit = layouts.find((l) => l.type === type);
    if (hit) return hit.part;
  }
  // Decks without typed layouts (generated ones): the layout of the slide most like this one.
  const used = deck.slides().map((s) => deck.layoutOf(s.part)).filter((p): p is string => !!p);
  // A title or closing slide looks like the cover: the first slide's layout.
  if ((kind === "title" || kind === "closing") && used[0]) return used[0];
  if (kind === "section") {
    const named = layouts.find((l) => /section/i.test(l.name));
    if (named) return named.part;
  }
  const typeOf = (part: string) => layouts.find((l) => l.part === part)?.type ?? "cust";
  // A content slide never takes the cover's layout: the first slide's, a cover type or a dark one.
  const content = (p: string) => COVER_KINDS.has(kind) || (p !== used[0] && !coverLike(deck, p, typeOf(p)));
  const withTitle = used.filter((p) => placeholders(deck.pkg, p).some((ph) => ph.type === "title") && content(p));
  const plain = used.filter(content);
  const pool = kind === "title" || kind === "closing" ? used : withTitle.length ? withTitle : plain.length ? plain : used;
  const counts = new Map<string, number>();
  for (const p of pool) counts.set(p, (counts.get(p) ?? 0) + 1);
  const best = [...counts.entries()].sort((a, b) => b[1] - a[1])[0]?.[0];
  if (best && content(best)) return best;
  // Nothing used fits: any layout with a title that is not a cover.
  const fallback = layouts.find((l) => !coverLike(deck, l.part, l.type) && placeholders(deck.pkg, l.part).some((ph) => ph.type === "title")) ?? layouts.find((l) => !coverLike(deck, l.part, l.type));
  return best && COVER_KINDS.has(kind) ? best : (fallback?.part ?? best ?? layouts[0]!.part);
}

// Decks this engine made carry its layouts (OFFICE_CONTENT and the rest). A
// slide added to one is made by the engine itself, in the deck's colours,
// fonts, footer and slide numbers, and copied in: every slide kind keeps its
// own look, not a list on a layout.

const OWN_LAYOUT = "OFFICE_CONTENT";

interface OwnDeckLook {
  theme: { headFont: string; bodyFont: string; colors: { ink: string; paper: string; accent: string; accent2: string; muted: string } };
  footer?: string;
  slideNumbers: boolean;
  aspect: "16:9" | "4:3";
}

/** The look of a deck this engine made, read back from its layouts and charts; undefined for other decks. */
function ownDeckLook(deck: Deck): OwnDeckLook | undefined {
  const layouts = deck.layouts();
  const content = layouts.find((l) => l.name === OWN_LAYOUT);
  if (!content) return undefined;
  const pkg = deck.pkg;
  const xml = pkg.need(content.part);
  const hex = (re: RegExp, d: string) => re.exec(xml)?.[1]?.toUpperCase() ?? d;
  const paper = backgroundRgb(pkg, content.part) ?? "FFFFFF";
  // The accent rule under the title is the first plain rectangle with a fill.
  const accent = hex(/<p:sp>(?:(?!<\/p:sp>)[\s\S])*?<a:prstGeom prst="rect">(?:(?!<\/p:sp>)[\s\S])*?<a:solidFill><a:srgbClr val="([0-9A-Fa-f]{6})"/, PALETTE.accent);
  const titleShape = /<p:sp>(?:(?!<\/p:sp>)[\s\S])*?<p:ph[^>]*type="title"[\s\S]*?<\/p:sp>/.exec(xml)?.[0] ?? "";
  const ink = /<a:srgbClr val="([0-9A-Fa-f]{6})"/.exec(titleShape)?.[1]?.toUpperCase() ?? PALETTE.ink;
  const headFont = /<a:latin typeface="([^"]+)"/.exec(titleShape)?.[1] ?? "Calibri";
  // The footer is the text shape that is not a placeholder; the slide number is a sldNum placeholder.
  const shapes = xml.match(/<p:sp>[\s\S]*?<\/p:sp>/g) ?? [];
  const footerShape = shapes.find((sp) => !sp.includes("<p:ph") && sp.includes("<a:t>"));
  const numShape = shapes.find((sp) => /<p:ph[^>]*type="sldNum"/.test(sp));
  const footer = footerShape ? [...footerShape.matchAll(/<a:t>([^<]*)<\/a:t>/g)].map((m) => m[1]).join("") : undefined;
  const small = footerShape ?? numShape ?? "";
  const muted = /<a:srgbClr val="([0-9A-Fa-f]{6})"/.exec(small)?.[1]?.toUpperCase() ?? PALETTE.muted;
  const bodyFont = /<a:latin typeface="([^"]+)"/.exec(small)?.[1] ?? headFont;
  // The second accent: the second series colour of a chart in the deck.
  let accent2: string = PALETTE.accent2;
  for (const name of pkg.names.filter((n) => /^ppt\/charts\/chart[^/]*\.xml$/.test(n))) {
    const sers = (pkg.text(name) ?? "").match(/<c:ser>[\s\S]*?<\/c:ser>/g) ?? [];
    const second = sers[1] && /<c:spPr>\s*<a:solidFill>\s*<a:srgbClr val="([0-9A-Fa-f]{6})"/.exec(sers[1])?.[1];
    if (second) {
      accent2 = second.toUpperCase();
      break;
    }
  }
  const { cx, cy } = deck.size();
  return {
    theme: { headFont, bodyFont, colors: { ink, paper, accent, accent2, muted } },
    ...(footer ? { footer: decodeEntities(footer) } : {}),
    slideNumbers: !!numShape,
    aspect: Math.abs(cx / cy - 4 / 3) < 0.05 ? "4:3" : "16:9",
  };
}

function decodeEntities(s: string): string {
  return s.replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, "&");
}

/** Makes the slide with the engine in the deck's look and copies it, with its charts and pictures, into the deck. */
async function engineSlide(deck: Deck, spec: SlideSpec, look: OwnDeckLook, slidePart: string): Promise<{ xml: string; rels: { id: string; type: string; target: string }[] }> {
  const { notes: _notes, ...slide } = spec as SlideSpec & { notes?: string };
  const parsed = DeckSpecSchema.safeParse({ title: "title" in slide && slide.title ? slide.title : "Slide", lang: deckLang(deck), aspect: look.aspect, theme: look.theme, footer: look.footer, slideNumbers: look.slideNumbers, slides: [slide] });
  if (!parsed.success) throw new EditError(`The slide spec is not valid: ${parsed.error.issues[0]?.message ?? ""}`);
  const compiled = new OfficePackage((await compileDeck(parsed.data)).bytes);
  const src = new Deck(compiled);
  const first = src.slides()[0]!;
  const layoutsByName = new Map(deck.layouts().map((l) => [l.name, l.part]));
  const done = new Map<string, string>();
  const rels: { id: string; type: string; target: string }[] = [];
  for (const r of compiled.rels(first.part)) {
    if (r.external) continue;
    const target = OfficePackage.resolve(first.part, r.target);
    if (r.type === REL.notesSlide) continue;
    if (r.type === REL.slideLayout) {
      const mine = layoutsByName.get(src.layoutName(target)) ?? layoutsByName.get(OWN_LAYOUT)!;
      rels.push({ id: r.id, type: r.type, target: OfficePackage.relative(slidePart, mine) });
      continue;
    }
    rels.push({ id: r.id, type: r.type, target: OfficePackage.relative(slidePart, copyTree(compiled, deck.pkg, target, done, (_n, x) => x)) });
  }
  return { xml: compiled.need(first.part), rels };
}

function themeInfo(pkg: OfficePackage, presPart: string): { accent: string; accent2: string; ink: string; head: string; body: string } {
  const master = pkg.related(presPart, "slideMaster")[0]?.name;
  const theme = master ? pkg.related(master, "theme")[0]?.name : undefined;
  const xml = theme ? (pkg.text(theme) ?? "") : "";
  const color = (name: string, d: string) => new RegExp(`<a:${name}>\\s*<a:srgbClr val="([0-9A-Fa-f]{6})"`).exec(xml)?.[1] ?? d;
  const font = (name: string) => new RegExp(`<a:${name}>\\s*<a:latin typeface="([^"]+)"`).exec(xml)?.[1] || "Arial";
  return { accent: color("accent1", "0F766E"), accent2: color("accent2", "D97706"), ink: color("dk2", "1F2937"), head: font("majorFont"), body: font("minorFont") };
}

/** The background colour of a layout (or its master), when it is a plain RGB fill. */
function backgroundRgb(pkg: OfficePackage, layoutPart: string): string | undefined {
  const master = pkg.related(layoutPart, "slideMaster")[0]?.name;
  for (const part of [layoutPart, master]) {
    const m = part ? /<p:bg>\s*<p:bgPr>\s*<a:solidFill>\s*<a:srgbClr val="([0-9A-Fa-f]{6})"/.exec(pkg.text(part) ?? "") : null;
    if (m) return m[1];
    if (part && /<p:bg>/.test(pkg.text(part) ?? "")) return undefined;
  }
  return undefined;
}

/** True for a background dark enough that text needs to be light. */
function isDark(rgb: string | undefined): boolean {
  if (!rgb) return false;
  const [r, g, b] = [0, 2, 4].map((i) => parseInt(rgb.slice(i, i + 2), 16) / 255).map((c) => (c <= 0.03928 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4));
  return 0.2126 * r! + 0.7152 * g! + 0.0722 * b! < 0.2;
}

function deckLang(deck: Deck): string {
  for (const s of deck.slides().slice(0, 5)) {
    const m = /<a:rPr\b[^>]*\blang="([^"]+)"/.exec(deck.pkg.need(s.part));
    if (m) return m[1]!;
  }
  return "en-US";
}

type Para = { text: string; level?: number; bold?: boolean; size?: number };

function bullets(list: readonly (string | { text: string; level?: number })[]): Para[] {
  return list.map((b) => (typeof b === "string" ? { text: b } : { text: b.text, level: b.level ?? 0 }));
}

class SlideBuilder {
  /** RGB for text boxes on a dark background; undefined keeps the master's text colour. */
  textColor?: string;
  private id = 2;
  readonly shapes: string[] = [];
  readonly rels: { type: string; target: string; id: string }[] = [];
  constructor(
    private readonly lang: string,
    private readonly bulletsInBoxes: boolean,
  ) {}

  private runs(p: Para): string {
    const props = `${p.size ? ` sz="${p.size}"` : ""}${p.bold ? ' b="1"' : ""}`;
    return `<a:r><a:rPr lang="${this.lang}"${props} dirty="0"/><a:t>${escapeText(showPlaceholders(p.text))}</a:t></a:r>`;
  }

  private paras(list: Para[], box: boolean, bulleted: boolean): string {
    return list
      .map((p) => {
        const lvl = p.level ? ` lvl="${p.level}"` : "";
        let pPr = lvl ? `<a:pPr${lvl}/>` : "";
        if (box && bulleted && this.bulletsInBoxes) {
          const mar = 285750 + (p.level ?? 0) * 342900;
          pPr = `<a:pPr marL="${mar}" indent="-285750"${lvl}><a:buFont typeface="Arial"/><a:buChar char="&#8226;"/></a:pPr>`;
        }
        return `<a:p>${pPr}${this.runs(p)}</a:p>`;
      })
      .join("");
  }

  placeholder(ph: LayoutPh, name: string, list: Para[]): void {
    const id = this.id++;
    const phXml = `<p:ph${ph.type !== "body" || !ph.idx ? ` type="${ph.type}"` : ""}${ph.idx ? ` idx="${ph.idx}"` : ""}/>`;
    this.shapes.push(
      `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${escapeAttr(name)} ${id - 1}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr>${phXml}</p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>${this.paras(list, false, false)}</p:txBody></p:sp>`,
    );
  }

  textBox(box: Box, name: string, list: Para[], opts: { bulleted?: boolean; anchor?: "t" | "ctr" | "b"; font?: string; align?: "l" | "ctr" } = {}): void {
    const id = this.id++;
    const body = this.paras(
      list.map((p) => ({ ...p })),
      true,
      !!opts.bulleted,
    ).replace(/<a:p>(?!<a:pPr)/g, opts.align ? `<a:p><a:pPr algn="${opts.align}"/>` : "<a:p>");
    const fill = this.textColor ? `<a:solidFill><a:srgbClr val="${this.textColor}"/></a:solidFill>` : "";
    const font = opts.font || fill ? body.replace(/<a:rPr ([^>]*?)\/>/g, `<a:rPr $1>${fill}${opts.font ? `<a:latin typeface="${escapeAttr(opts.font)}"/>` : ""}</a:rPr>`) : body;
    this.shapes.push(
      `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${escapeAttr(name)} ${id - 1}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${Math.round(box.x)}" y="${Math.round(box.y)}"/><a:ext cx="${Math.round(box.w)}" cy="${Math.round(box.h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="square" rtlCol="0" anchor="${opts.anchor ?? "t"}"><a:normAutofit/></a:bodyPr><a:lstStyle/>${font}</p:txBody></p:sp>`,
    );
  }

  table(box: Box, columns: string[], rows: (string | number | null)[][], align: ("left" | "center" | "right")[] | undefined, lastRow: boolean, lang: string): void {
    const id = this.id++;
    const w = Math.floor(box.w / columns.length);
    const h = Math.min(457200, Math.floor(box.h / (rows.length + 1)));
    const numeric = columns.map((_, i) => rows.every((r) => r[i] === null || typeof r[i] === "number"));
    const fmt = new Intl.NumberFormat(lang, { maximumFractionDigits: 2 });
    const cell = (v: string | number | null, i: number, bold: boolean) => {
      const a = align?.[i] ?? (numeric[i] ? "right" : "left");
      const algn = a === "left" ? "" : ` algn="${a === "right" ? "r" : "ctr"}"`;
      const text = v === null ? "" : typeof v === "number" ? fmt.format(v) : showPlaceholders(v);
      const run = text ? `<a:r><a:rPr lang="${this.lang}" sz="1400"${bold ? ' b="1"' : ""} dirty="0"/><a:t>${escapeText(text)}</a:t></a:r>` : `<a:endParaRPr lang="${this.lang}" sz="1400"/>`;
      return `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p>${algn ? `<a:pPr${algn}/>` : ""}${run}</a:p></a:txBody><a:tcPr/></a:tc>`;
    };
    const tr = (cells: (string | number | null)[], bold: boolean) => `<a:tr h="${h}">${columns.map((_, i) => cell(cells[i] ?? null, i, bold)).join("")}</a:tr>`;
    this.shapes.push(
      `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="Table ${id - 1}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="${Math.round(box.x)}" y="${Math.round(box.y)}"/><a:ext cx="${w * columns.length}" cy="${h * (rows.length + 1)}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1" bandRow="1"${lastRow ? ' lastRow="1"' : ""}><a:tableStyleId>{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}</a:tableStyleId></a:tblPr><a:tblGrid>${columns.map(() => `<a:gridCol w="${w}"/>`).join("")}</a:tblGrid>${tr(columns, true)}${rows.map((r) => tr(r, false)).join("")}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`,
    );
  }

  chart(box: Box, rid: string): void {
    const id = this.id++;
    this.shapes.push(
      `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="Chart ${id - 1}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="${Math.round(box.x)}" y="${Math.round(box.y)}"/><a:ext cx="${Math.round(box.w)}" cy="${Math.round(box.h)}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="${rid}"/></a:graphicData></a:graphic></p:graphicFrame>`,
    );
  }

  xml(): string {
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<p:sld ${NS_P}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>${this.shapes.join("")}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;
  }
}

/** Builds the slide's chart with the engine, in the deck's theme colours and fonts, and copies it in. */
async function chartPart(deck: Deck, spec: Extract<SlideSpec, { kind: "chart" }>, slidePart: string): Promise<string> {
  const t = themeInfo(deck.pkg, deck.presPart);
  const parsed = DeckSpecSchema.safeParse({
    title: spec.title,
    theme: { headFont: t.head, bodyFont: t.body, colors: { accent: t.accent, accent2: t.accent2 } },
    slides: [{ kind: "chart", title: spec.title, chart: spec.chart }],
    slideNumbers: false,
  });
  if (!parsed.success) throw new EditError(`The chart spec is not valid: ${parsed.error.issues[0]?.message ?? ""}`);
  const compiled = new OfficePackage((await compileDeck(parsed.data)).bytes);
  const src = new Deck(compiled);
  const first = src.slides()[0]!;
  const chart = compiled.related(first.part, "chart")[0];
  if (!chart) throw new EditError("The engine made no chart for this spec");
  const name = copyTree(compiled, deck.pkg, chart.name, new Map(), (_n, xml) => xml);
  return OfficePackage.relative(slidePart, name);
}

function bodyBox(deck: Deck, layoutPart: string, titleBox: Box | undefined): Box {
  const { cx, cy } = deck.size();
  const layoutBody = placeholders(deck.pkg, layoutPart).find((p) => (p.type === "body" || p.type === "obj") && p.box);
  if (layoutBody?.box) return layoutBody.box;
  const master = deck.pkg.related(layoutPart, "slideMaster")[0]?.name;
  const masterBody = master ? placeholders(deck.pkg, master).find((p) => p.type === "body" && p.box) : undefined;
  if (masterBody?.box) return masterBody.box;
  const x = titleBox?.x ?? cx * 0.05;
  const w = titleBox?.w ?? cx * 0.9;
  const y = titleBox ? titleBox.y + titleBox.h + cy * 0.03 : cy * 0.25;
  return { x, y, w, h: Math.max(cy * 0.3, cy * 0.9 - y) };
}

function phBox(deck: Deck, layoutPart: string, types: string[]): Box | undefined {
  const own = placeholders(deck.pkg, layoutPart).find((p) => types.includes(p.type));
  if (own?.box) return own.box;
  const master = deck.pkg.related(layoutPart, "slideMaster")[0]?.name;
  return master ? placeholders(deck.pkg, master).find((p) => types.includes(p.type))?.box : undefined;
}

export interface AddedSlide {
  number: number;
  layout: string;
  notes: boolean;
  /** Set when the slide kind could not keep its own look in this deck. */
  note?: string;
}

export async function addSlide(deck: Deck, spec: SlideSpec, position: number | undefined, layoutName: string | undefined): Promise<AddedSlide> {
  const pkg = deck.pkg;
  const look = layoutName ? undefined : ownDeckLook(deck);
  if (look) {
    const slidePart = pkg.freeName("ppt/slides/slide#.xml");
    const made = await engineSlide(deck, spec, look, slidePart);
    const notes = addNotes(deck, spec, slidePart, made.rels);
    pkg.write(slidePart, made.xml);
    writeSlideRels(slidePart, made.rels, pkg);
    pkg.addOverride(slidePart, CT.slide);
    const number = insertInList(deck, slidePart, position);
    const layoutPart = OfficePackage.resolve(slidePart, made.rels.find((r) => r.type === REL.slideLayout)!.target);
    return { number, layout: deck.layoutName(layoutPart), notes };
  }
  if (spec.kind === "imageText") throw new EditError("add_slide takes imageText slides only in decks made by create_deck; here use bullets or twoColumn and add the picture in PowerPoint");
  const layoutPart = chooseLayout(deck, spec.kind, layoutName);
  const phs = placeholders(pkg, layoutPart);
  const { cx, cy } = deck.size();
  const lang = deckLang(deck);
  const b = new SlideBuilder(lang, true);
  const slidePart = pkg.freeName("ppt/slides/slide#.xml");
  const rels: { type: string; target: string }[] = [{ type: REL.slideLayout, target: OfficePackage.relative(slidePart, layoutPart) }];
  const t = themeInfo(pkg, deck.presPart);
  if (isDark(backgroundRgb(pkg, layoutPart))) b.textColor = "FFFFFF";

  const titlePh = phs.find((p) => p.type === "title" || p.type === "ctrTitle");
  const titleBox = phBox(deck, layoutPart, ["title", "ctrTitle"]) ?? { x: cx * 0.05, y: cy * 0.06, w: cx * 0.9, h: cy * 0.14 };
  const big = spec.kind === "title" || spec.kind === "section" || spec.kind === "closing";
  if (titlePh) b.placeholder(titlePh, "Title", [{ text: spec.title }]);
  else b.textBox(big ? { x: cx * 0.08, y: cy * 0.3, w: cx * 0.84, h: cy * 0.2 } : titleBox, "Title", [{ text: spec.title, bold: true, size: big ? 4000 : 2800 }], { anchor: big ? "b" : "t", font: t.head });

  const body = bodyBox(deck, layoutPart, titlePh?.box ?? titleBox);
  const bodyPhs = phs.filter((p) => p.type === "body" || p.type === "obj" || p.type === "subTitle").sort((a, c) => (a.box?.x ?? 0) - (c.box?.x ?? 0));
  const textPh = bodyPhs.find((p) => p.type !== "subTitle") ?? bodyPhs[0];
  const subtitle = (text: string[]) => {
    const ph = phs.find((p) => p.type === "subTitle") ?? textPh;
    const list = text.map((x) => ({ text: x }));
    if (ph) b.placeholder(ph, "Subtitle", list);
    else b.textBox({ x: cx * 0.08, y: cy * 0.52, w: cx * 0.84, h: cy * 0.2 }, "Subtitle", list.map((p) => ({ ...p, size: 2000 })), { font: t.body });
  };

  switch (spec.kind) {
    case "title":
    case "section":
      if (spec.subtitle) subtitle([spec.subtitle]);
      break;
    case "closing": {
      const lines = [spec.subtitle, spec.contact].filter((x): x is string => !!x);
      if (lines.length) subtitle(lines);
      break;
    }
    case "bullets":
    case "timeline":
    case "cards":
    case "decision":
    case "agenda":
    case "comparison":
    case "kpis":
    case "quote": {
      const list: Para[] = spec.kind === "bullets" ? bullets(spec.bullets) : spec.kind === "timeline" ? spec.steps.map((s) => ({ text: `${s.label}: ${s.title}${s.body ? `. ${s.body}` : ""}` })) : structuredList(spec)!;
      if (textPh && textPh.type !== "subTitle") b.placeholder(textPh, "Content", list);
      else b.textBox(body, "Content", list.map((p) => ({ ...p, size: 2000 })), { bulleted: true, font: t.body });
      break;
    }
    case "twoColumn": {
      const cols = [spec.left, spec.right].map((c) => [...(c.heading ? [{ text: c.heading, bold: true }] : []), ...bullets(c.bullets)]);
      const two = bodyPhs.filter((p) => p.type !== "subTitle");
      if (two.length >= 2) {
        b.placeholder(two[0]!, "Content", cols[0]!);
        b.placeholder(two[1]!, "Content", cols[1]!);
      } else {
        const gap = body.w * 0.04;
        const w = (body.w - gap) / 2;
        cols.forEach((list, i) => b.textBox({ x: body.x + i * (w + gap), y: body.y, w, h: body.h }, "Content", list.map((p) => ({ ...p, size: 1800 })), { bulleted: true, font: t.body }));
      }
      break;
    }
    case "stat": {
      const gap = body.w * 0.04;
      const n = spec.stats.length;
      const w = (body.w - gap * (n - 1)) / n;
      spec.stats.forEach((s, i) =>
        b.textBox({ x: body.x + i * (w + gap), y: body.y + body.h * 0.15, w, h: body.h * 0.6 }, "Stat", [{ text: s.value, bold: true, size: n > 2 ? 4000 : 5400 }, { text: s.caption, size: 1600 }], { anchor: "ctr", font: t.body, align: "ctr" }),
      );
      break;
    }
    case "table":
      b.table(body, spec.columns, spec.rows, spec.align, !!spec.highlightLastRow, lang);
      break;
    case "chart": {
      const takeaway = spec.takeaway ? body.h * 0.14 : 0;
      const target = await chartPart(deck, spec, slidePart);
      rels.push({ type: REL.chart, target });
      b.chart({ ...body, h: body.h - takeaway }, `rId${rels.length}`);
      if (spec.takeaway) b.textBox({ x: body.x, y: body.y + body.h - takeaway, w: body.w, h: takeaway }, "Takeaway", [{ text: spec.takeaway, size: 1600 }], { font: t.body });
      break;
    }
  }

  const relList = rels.map((r, i) => ({ id: `rId${i + 1}`, ...r }));
  const notes = addNotes(deck, spec, slidePart, relList);
  pkg.write(slidePart, b.xml());
  writeSlideRels(slidePart, relList, pkg);
  pkg.addOverride(slidePart, CT.slide);
  const number = insertInList(deck, slidePart, position);
  const flattened = structuredList(spec) !== undefined || spec.kind === "timeline";
  return {
    number,
    layout: deck.layoutName(layoutPart),
    notes,
    ...(flattened ? { note: `Slide ${number}: a ${spec.kind} slide keeps its own look only in decks made by create_deck; in this deck it went in as a list on the deck's own layout` } : {}),
  };
}

function writeSlideRels(slidePart: string, rels: { id: string; type: string; target: string }[], pkg: OfficePackage): void {
  pkg.write(
    OfficePackage.relsName(slidePart),
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.map((r) => `<Relationship Id="${escapeAttr(r.id)}" Type="${r.type}" Target="${escapeAttr(r.target)}"/>`).join("")}</Relationships>`,
  );
}

/** Speaker notes for a slide that has none yet: a notes part linked from the slide's rels. False when the deck has no notes master. */
export function createNotes(deck: Deck, slidePart: string, text: string): boolean {
  const rels = deck.pkg.rels(slidePart).map((r) => ({ id: r.id, type: r.type, target: r.target }));
  const made = addNotes(deck, { kind: "bullets", title: "", bullets: [], notes: text } as unknown as SlideSpec, slidePart, rels);
  if (!made) return false;
  const added = rels[rels.length - 1]!;
  deck.pkg.addRel(slidePart, added.type, added.target);
  return true;
}

/** Speaker notes for a new slide, when the deck has a notes master; adds the relationship to `rels`. */
function addNotes(deck: Deck, spec: SlideSpec, slidePart: string, rels: { id: string; type: string; target: string }[]): boolean {
  const pkg = deck.pkg;
  const lang = deckLang(deck);
  const notesMaster = pkg.related(deck.presPart, "notesMaster")[0]?.name;
  if (!spec.notes || !notesMaster) return false;
  {
    const notesPart = pkg.freeName("ppt/notesSlides/notesSlide#.xml");
    pkg.write(
      notesPart,
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<p:notes ${NS_P}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp><p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>${spec.notes
        .split(/\n+/)
        .map((line) => `<a:p><a:r><a:rPr lang="${lang}" dirty="0"/><a:t>${escapeText(line)}</a:t></a:r></a:p>`)
        .join("")}</p:txBody></p:sp></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>`,
    );
    pkg.write(
      OfficePackage.relsName(notesPart),
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL.notesMaster}" Target="${OfficePackage.relative(notesPart, notesMaster)}"/><Relationship Id="rId2" Type="${REL.slide}" Target="${OfficePackage.relative(notesPart, slidePart)}"/></Relationships>`,
    );
    pkg.addOverride(notesPart, CT.notesSlide);
    const used = new Set(rels.map((r) => r.id));
    let n = rels.length + 1;
    while (used.has(`rId${n}`)) n++;
    rels.push({ id: `rId${n}`, type: REL.notesSlide, target: OfficePackage.relative(slidePart, notesPart) });
  }
  return true;
}

/** Adds the slide to the deck's slide list at `position` (default last); returns its number. */
function insertInList(deck: Deck, slidePart: string, position: number | undefined): number {
  const pkg = deck.pkg;
  // The slide list: a new id and relationship, at the position asked for.
  const rid = pkg.addRel(deck.presPart, REL.slide, OfficePackage.relative(deck.presPart, slidePart));
  const xml = deck.presXml;
  const root = parseXml(xml);
  const list = slideIdList(root);
  const ids = slideIdNodes(root).map((n) => Number(attr(xml, n, "id")));
  const id = Math.max(255, ...ids) + 1;
  const entry = `<p:sldId id="${id}" r:id="${rid}"/>`;
  const items = list ? kids(list, "sldId") : [];
  const index = Math.min(Math.max(1, position ?? items.length + 1), items.length + 1) - 1;
  let next: string;
  if (!list) {
    const masters = descendants(root, "sldMasterIdLst")[0]!;
    next = xml.slice(0, masters.end) + `<p:sldIdLst>${entry}</p:sldIdLst>` + xml.slice(masters.end);
  } else if (list.selfClosing) next = xml.slice(0, list.start) + `<p:sldIdLst>${entry}</p:sldIdLst>` + xml.slice(list.end);
  else {
    const at = index < items.length ? items[index]!.start : list.closeStart;
    next = xml.slice(0, at) + entry + xml.slice(at);
  }
  pkg.write(deck.presPart, addToSection(next, id, index > 0 ? ids[index - 1] : undefined));
  updateSlideCount(deck);
  return index + 1;
}

/** Keeps PowerPoint sections in step: a new or moved slide joins the section of the slide before it. */
function addToSection(xml: string, id: number, after: number | undefined): string {
  if (!xml.includes("sectionLst")) return xml;
  const root = parseXml(xml);
  const sections = descendants(root, "section");
  if (!sections.length) return xml;
  for (const s of sections) {
    const list = kid(s, "sldIdLst");
    if (!list || list.selfClosing) continue;
    const hit = after !== undefined ? kids(list, "sldId").find((n) => attr(xml, n, "id") === String(after)) : undefined;
    if (hit) return xml.slice(0, hit.end) + `<p14:sldId id="${id}"/>` + xml.slice(hit.end);
  }
  const first = kid(sections[0]!, "sldIdLst");
  if (!first) return xml;
  if (first.selfClosing) return xml.slice(0, first.start) + `<p14:sldIdLst><p14:sldId id="${id}"/></p14:sldIdLst>` + xml.slice(first.end);
  return xml.slice(0, first.openEnd) + `<p14:sldId id="${id}"/>` + xml.slice(first.openEnd);
}

function removeFromSections(xml: string, id: string): string {
  return xml.replace(new RegExp(`<p14:sldId id="${id}"\\s*/>`, "g"), "");
}

function updateSlideCount(deck: Deck): void {
  const app = deck.pkg.text("docProps/app.xml");
  if (!app) return;
  const next = app.replace(/<Slides>\d+<\/Slides>/, `<Slides>${deck.slides().length}</Slides>`);
  if (next !== app) deck.pkg.write("docProps/app.xml", next);
}

/** Parts any relationship in the package still points at. */
function referenced(pkg: OfficePackage): Set<string> {
  const out = new Set<string>();
  for (const name of pkg.names) {
    if (!name.endsWith(".rels")) continue;
    const owner = name.replace(/_rels\/([^/]+)\.rels$/, "$1").replace(/^_rels\/\.rels$/, "");
    for (const r of pkg.rels(owner === name ? "" : owner)) if (!r.external) out.add(OfficePackage.resolve(owner, r.target));
  }
  return out;
}

export function deleteSlide(deck: Deck, slide: SlideInfo): string[] {
  const pkg = deck.pkg;
  if (deck.slides().length === 1) throw new EditError("This is the only slide; a deck needs at least one");
  const xml = deck.presXml;
  const root = parseXml(xml);
  const node = slideIdNodes(root).find((n) => attr(xml, n, "id") === slide.id)!;
  const splices: Splice[] = [{ start: node.start, end: node.end, text: "" }];
  // Custom shows that list the slide.
  for (const n of descendants(root, "sld")) if (attr(xml, n, "r:id") === slide.rid && n.parent?.local === "sldLst") splices.push({ start: n.start, end: n.end, text: "" });
  pkg.write(deck.presPart, removeFromSections(applySplices(xml, splices), slide.id));
  pkg.removeRel(deck.presPart, slide.rid);

  // The slide, its notes, and parts nothing else uses (charts, embedded workbooks, media).
  const removed: string[] = [];
  const drop = (part: string) => {
    const children = pkg.rels(part).filter((r) => !r.external).map((r) => OfficePackage.resolve(part, r.target));
    pkg.remove(part);
    pkg.remove(OfficePackage.relsName(part));
    pkg.removeOverride(part);
    removed.push(part);
    const still = referenced(pkg);
    for (const c of children) {
      if (still.has(c) || !pkg.has(c)) continue;
      if (/slideLayout|slideMaster|notesMaster|theme/.test(c)) continue;
      drop(c);
    }
  };
  drop(slide.part);
  updateSlideCount(deck);
  return removed;
}

export function moveSlide(deck: Deck, slide: SlideInfo, to: number): number {
  const xml = deck.presXml;
  const root = parseXml(xml);
  const items = slideIdNodes(root);
  const target = Math.min(Math.max(1, to), items.length);
  const texts = items.map((n) => xml.slice(n.start, n.end));
  const [moved] = texts.splice(slide.number - 1, 1);
  texts.splice(target - 1, 0, moved!);
  let next = xml.slice(0, items[0]!.start) + texts.join("") + xml.slice(items[items.length - 1]!.end);
  if (next.includes("sectionLst")) {
    const ids = texts.map((t) => /\bid="(\d+)"/.exec(t)![1]!);
    next = addToSection(removeFromSections(next, slide.id), Number(slide.id), target > 1 ? Number(ids[target - 2]) : undefined);
  }
  deck.pkg.write(deck.presPart, next);
  return target;
}

export { startTag, withAttr };

import { EditError, matchText, nearest, norm } from "../errors";
import { OfficePackage } from "../package";
import { DRAWING, paragraphText } from "../runs";
import { attr, descendants, kid, parseXml, path, type XmlNode } from "../xml";

// The deck as the edit ops see it: slides in show order with their parts,
// layouts, text shapes and charts.

export const REL = {
  slide: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide",
  slideLayout: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout",
  notesSlide: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide",
  notesMaster: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster",
  chart: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart",
};

export const CT = {
  slide: "application/vnd.openxmlformats-officedocument.presentationml.slide+xml",
  notesSlide: "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml",
};

export interface SlideInfo {
  /** 1-based position in the show. */
  number: number;
  id: string;
  rid: string;
  part: string;
}

export interface Shape {
  node: XmlNode;
  name: string;
  /** Placeholder type (`title`, `body`, `ctrTitle`, ...) or undefined; a placeholder with only an idx is `body`. */
  ph?: string;
  phIdx?: string;
  text: string;
  txBody?: XmlNode;
}

export class Deck {
  readonly pkg: OfficePackage;
  readonly presPart: string;

  constructor(pkg: OfficePackage) {
    this.pkg = pkg;
    this.presPart = pkg.mainPart();
  }

  get presXml(): string {
    return this.pkg.need(this.presPart);
  }

  slides(): SlideInfo[] {
    const xml = this.presXml;
    const rels = new Map(this.pkg.rels(this.presPart).map((r) => [r.id, r]));
    return slideIdNodes(parseXml(xml)).map((n, i) => {
      const rid = attr(xml, n, "r:id") ?? "";
      return { number: i + 1, id: attr(xml, n, "id") ?? "", rid, part: OfficePackage.resolve(this.presPart, rels.get(rid)?.target ?? "") };
    });
  }

  shapes(part: string): { xml: string; root: XmlNode; shapes: Shape[] } {
    const xml = this.pkg.need(part);
    const root = parseXml(xml);
    const shapes: Shape[] = [];
    for (const sp of descendants(root, "sp")) {
      const cNvPr = path(sp, "nvSpPr", "cNvPr");
      const ph = path(sp, "nvSpPr", "nvPr", "ph");
      const txBody = kid(sp, "txBody");
      const type = ph ? (attr(xml, ph, "type") ?? "body") : undefined;
      const text = txBody
        ? descendants(txBody, "p")
            .map((p) => paragraphText(xml, p, DRAWING).text)
            .join("\n")
        : "";
      shapes.push({ node: sp, name: cNvPr ? (attr(xml, cNvPr, "name") ?? "") : "", ph: type, phIdx: ph ? attr(xml, ph, "idx") : undefined, text, txBody });
    }
    return { xml, root, shapes };
  }

  title(part: string): string {
    const { shapes } = this.shapes(part);
    const t = shapes.find((s) => s.ph === "title" || s.ph === "ctrTitle") ?? shapes.find((s) => s.text.trim());
    return t?.text.replace(/\n/g, " ").trim() ?? "";
  }

  /** A slide by number or title text. */
  slide(ref: number | string): SlideInfo {
    const slides = this.slides();
    if (typeof ref === "number") {
      const s = slides[ref - 1];
      if (!s) throw new EditError(`Slide ${ref} does not exist; the deck has ${slides.length} slides`);
      return s;
    }
    const titles = slides.map((s) => this.title(s.part));
    const hits = matchText(ref, titles);
    const loose = hits.length ? hits : titles.map((t, i) => (norm(t).includes(norm(ref)) ? i : -1)).filter((i) => i >= 0);
    if (loose.length === 0) throw new EditError(`No slide titled "${ref}"`, nearest(ref, titles).map((t) => `${titles.indexOf(t) + 1}: ${t}`));
    if (loose.length > 1) throw new EditError(`"${ref}" matches slides ${loose.map((i) => i + 1).join(", ")}; give the slide number`, loose.map((i) => `${i + 1}: ${titles[i]}`));
    return slides[loose[0]!]!;
  }

  layoutOf(slidePart: string): string | undefined {
    return this.pkg.related(slidePart, "slideLayout")[0]?.name;
  }

  layoutName(layoutPart: string): string {
    const xml = this.pkg.need(layoutPart);
    const c = descendants(parseXml(xml), "cSld")[0];
    return (c && attr(xml, c, "name")) || layoutPart.split("/").pop()!;
  }

  /** Every layout of every master: part, name, type. */
  layouts(): { part: string; name: string; type: string }[] {
    const out: { part: string; name: string; type: string }[] = [];
    for (const m of this.pkg.related(this.presPart, "slideMaster")) {
      for (const l of this.pkg.related(m.name, "slideLayout")) {
        const xml = this.pkg.need(l.name);
        const root = parseXml(xml);
        const node = path(root, "sldLayout");
        out.push({ part: l.name, name: this.layoutName(l.name), type: (node && attr(xml, node, "type")) ?? "cust" });
      }
    }
    return out;
  }

  /** Slide size in EMU. */
  size(): { cx: number; cy: number } {
    const xml = this.presXml;
    const n = descendants(parseXml(xml), "sldSz")[0];
    return { cx: Number(n ? attr(xml, n, "cx") : 12192000), cy: Number(n ? attr(xml, n, "cy") : 6858000) };
  }

  /** Charts on a slide: frame node, chart part and its title. */
  charts(slidePart: string): { frame: XmlNode; part: string; title: string; xml: string }[] {
    const xml = this.pkg.need(slidePart);
    const rels = new Map(this.pkg.rels(slidePart).map((r) => [r.id, r]));
    const out: { frame: XmlNode; part: string; title: string; xml: string }[] = [];
    for (const g of descendants(parseXml(xml), "graphicFrame")) {
      const c = descendants(g, "chart")[0];
      const rid = c ? attr(xml, c, "r:id") : undefined;
      const rel = rid ? rels.get(rid) : undefined;
      if (!rel) continue;
      const part = OfficePackage.resolve(slidePart, rel.target);
      const cx = this.pkg.text(part) ?? "";
      const title = descendants(parseXml(cx), "title")[0];
      const text = title ? descendants(title, "t").map((t) => cx.slice(t.openEnd, t.closeStart)).join("") : "";
      out.push({ frame: g, part, title: text, xml });
    }
    return out;
  }
}

/** The show's `p:sldId` entries (not the ones PowerPoint sections list in `p14:sldIdLst`). */
export function slideIdList(root: XmlNode): XmlNode | undefined {
  const pres = path(root, "presentation");
  return pres ? kid(pres, "sldIdLst") : undefined;
}

export function slideIdNodes(root: XmlNode): XmlNode[] {
  const list = slideIdList(root);
  return list ? list.children.filter((c) => c.local === "sldId") : [];
}

/** Placeholder ref names to the types that match them. */
export const PH_TYPES: Record<string, string[]> = {
  title: ["title", "ctrTitle"],
  subtitle: ["subTitle"],
  body: ["body", "obj"],
  footer: ["ftr"],
  date: ["dt"],
  slideNumber: ["sldNum"],
};

export function findShape(deck: Deck, slide: SlideInfo, ref: { placeholder?: string; name?: string; text?: string; index?: number }): Shape {
  const { shapes } = deck.shapes(slide.part);
  const texty = shapes.filter((s) => s.txBody);
  let hits: Shape[];
  let what: string;
  if (ref.placeholder) {
    const types = PH_TYPES[ref.placeholder] ?? [ref.placeholder];
    hits = texty.filter((s) => s.ph && types.includes(s.ph));
    what = `${ref.placeholder} placeholder`;
  } else if (ref.name) {
    hits = texty.filter((s) => norm(s.name) === norm(ref.name!));
    what = `shape named "${ref.name}"`;
  } else if (ref.text) {
    hits = texty.filter((s) => norm(s.text).includes(norm(ref.text!)));
    what = `shape with text "${ref.text}"`;
  } else {
    hits = texty;
    what = "text shape";
  }
  const n = ref.index ?? 1;
  const hit = hits[n - 1];
  if (!hit) {
    const list = texty.map((s) => `${s.name}${s.ph ? ` (${s.ph})` : ""}: ${s.text.replace(/\n/g, " / ").slice(0, 60)}`);
    throw new EditError(hits.length ? `Slide ${slide.number} has ${hits.length} ${what}${hits.length === 1 ? "" : "s"}, not ${n}` : `No ${what} on slide ${slide.number}`, list.slice(0, 8));
  }
  return hit;
}

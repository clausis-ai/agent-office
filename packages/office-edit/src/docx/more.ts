import { EditError, nearest } from "../errors";
import { OfficePackage } from "../package";
import { paragraphText, WORD, type TrackInfo } from "../runs";
import { applySplices, attr, descendants, escapeAttr, escapeText, kid, kids, parseXml, path, type Splice, type XmlNode } from "../xml";

// Table rows and comments in a document the person gave: a row copied from
// the one it follows, so it keeps the table's borders, shading and fonts; a
// comment on a piece of text, as a reviewer leaves it in Word.

const COMMENTS_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments";
const COMMENTS_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml";
const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

const clean = (s: string) => s.replace(/\s+/g, " ").trim().toLowerCase();

const insMark = (t: TrackInfo) => `<w:ins w:id="${t.nextId()}" w:author="${escapeAttr(t.author)}" w:date="${t.date}"/>`;

function cellText(xml: string, tc: XmlNode): string {
  return descendants(tc, "p")
    .map((p) => paragraphText(xml, p, WORD).text)
    .join(" ");
}

/** A copy of row `tr` with each cell's text set to `values[i]`; each cell keeps its first paragraph's and first run's look. */
function rowCopy(xml: string, tr: XmlNode, values: readonly (string | number | null)[], lang: string, track?: TrackInfo): string {
  const fmt = new Intl.NumberFormat(lang, { maximumFractionDigits: 2 });
  const cells = kids(tr, "tc");
  const splices: Splice[] = [];
  cells.forEach((tc, i) => {
    const v = values[i];
    const text = v === null || v === undefined ? "" : typeof v === "number" ? fmt.format(v) : v;
    const paras = kids(tc, "p");
    const first = paras[0];
    if (!first) return;
    const pPr = kid(first, "pPr");
    const run = descendants(first, "r").find((r) => kid(r, "t"));
    const rPr = run ? kid(run, "rPr") : undefined;
    const rPrXml = rPr ? xml.slice(rPr.start, rPr.end) : "";
    let pPrXml = pPr ? xml.slice(pPr.start, pPr.end) : "";
    if (track) {
      const mark = `<w:rPr>${insMark(track)}</w:rPr>`;
      pPrXml = pPrXml ? pPrXml.replace(/<w:rPr>[\s\S]*?<\/w:rPr>|<w:rPr\/>/, "").replace(/<\/w:pPr>$/, `${mark}</w:pPr>`).replace(/^<w:pPr\/>$/, `<w:pPr>${mark}</w:pPr>`) : `<w:pPr>${mark}</w:pPr>`;
    }
    const r = text ? `<w:r>${rPrXml}<w:t xml:space="preserve">${escapeText(text)}</w:t></w:r>` : "";
    const runXml = r && track ? `<w:ins w:id="${track.nextId()}" w:author="${escapeAttr(track.author)}" w:date="${track.date}">${r}</w:ins>` : r;
    const p = `<w:p>${pPrXml}${runXml}</w:p>`;
    // The cell keeps its properties; its paragraphs become the one new paragraph.
    splices.push({ start: paras[0]!.start, end: paras[paras.length - 1]!.end, text: p });
  });
  let out = applySplices(xml, splices).slice(tr.start, tr.end + splices.reduce((n, s) => n + s.text.length - (s.end - s.start), 0));
  // A copied header row is not a header; a tracked row is marked inserted.
  out = out.replace(/<w:tblHeader\/>/, "");
  if (track) {
    out = /<w:trPr>/.test(out) ? out.replace(/<w:trPr>/, `<w:trPr>${insMark(track)}`) : out.replace(/^(<w:tr\b[^>]*>(?:<w:tblPrEx>[\s\S]*?<\/w:tblPrEx>)?)/, `$1<w:trPr>${insMark(track)}</w:trPr>`);
  }
  return out;
}

export interface AddRowOp {
  after: string;
  table?: string;
  values: (string | number | null)[];
}

/** Adds a row after the row whose first cell reads `after`, in the table that contains `table` when given. */
export function addTableRow(pkg: OfficePackage, doc: string, op: AddRowOp, lang: string, track?: TrackInfo): string {
  const xml = pkg.need(doc);
  const body = path(parseXml(xml), "document", "body");
  if (!body) throw new EditError("The document has no body");
  const tables = descendants(body, "tbl").filter((t) => !op.table || clean(cellsOf(xml, t).join(" ")).includes(clean(op.table)));
  if (!tables.length) throw new EditError(op.table ? `No table contains "${op.table}"` : "The document has no table");
  const want = clean(op.after);
  const hits: { tr: XmlNode; cols: number }[] = [];
  const firsts: string[] = [];
  for (const t of tables) {
    for (const tr of kids(t, "tr")) {
      const first = kids(tr, "tc")[0];
      if (!first) continue;
      const text = cellText(xml, first);
      firsts.push(text.trim());
      if (clean(text) === want) hits.push({ tr, cols: kids(tr, "tc").length });
    }
  }
  if (!hits.length) throw new EditError(`No table row starts with "${op.after}"`, nearest(op.after, firsts.filter(Boolean)));
  if (hits.length > 1) throw new EditError(`${hits.length} table rows start with "${op.after}"; give table (text in the table you mean)`);
  const { tr, cols } = hits[0]!;
  if (op.values.length > cols) throw new EditError(`The row has ${cols} cells; ${op.values.length} values were given`);
  const row = rowCopy(xml, tr, op.values, lang, track);
  pkg.write(doc, xml.slice(0, tr.end) + row + xml.slice(tr.end));
  return `added a table row after ${JSON.stringify(op.after)}: ${op.values.map((v) => (v === null ? "" : String(v))).join(" | ")}${track ? " as tracked change" : ""}`;
}

function cellsOf(xml: string, t: XmlNode): string[] {
  return descendants(t, "tc").map((tc) => cellText(xml, tc));
}

/** The comments part, made when the document has none. */
function commentsPart(pkg: OfficePackage, doc: string): string {
  const found = pkg.related(doc, "comments")[0]?.name;
  if (found) return found;
  const part = OfficePackage.resolve(doc, "comments.xml");
  pkg.write(part, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:comments xmlns:w="${W_NS}"></w:comments>`);
  pkg.addRel(doc, COMMENTS_TYPE, "comments.xml");
  pkg.addOverride(part, COMMENTS_CT);
  return part;
}

export interface AddCommentOp {
  on: string;
  text: string;
  author: string;
  initials?: string;
  occurrence: number;
}

/** Anchors a comment on the runs that hold `on` (the first paragraph where it occurs, or the nth occurrence). */
export function addComment(pkg: OfficePackage, doc: string, op: AddCommentOp, date: string): string {
  const xml = pkg.need(doc);
  const root = parseXml(xml);
  let seen = 0;
  for (const p of descendants(root, "p")) {
    const para = paragraphText(xml, p, WORD);
    const lower = para.text.toLowerCase();
    const needle = op.on.toLowerCase();
    for (let at = lower.indexOf(needle); at >= 0; at = lower.indexOf(needle, at + 1)) {
      if (++seen !== op.occurrence) continue;
      const first = para.runs[para.at[at]!.run]!.node;
      const last = para.runs[para.at[at + needle.length - 1]!.run]!.node;
      // A run inside a hyperlink or an insertion: the range goes around that container, so it stays well formed.
      const outer = (n: XmlNode): XmlNode => (n.parent && n.parent !== p && n.parent.local !== "p" ? outer(n.parent) : n);
      const a = outer(first);
      const z = outer(last);
      const part = commentsPart(pkg, doc);
      const cx = pkg.need(part);
      const ids = [...cx.matchAll(/<w:comment\b[^>]*\bw:id="(\d+)"/g), ...xml.matchAll(/<w:comment(?:RangeStart|Reference)\b[^>]*\bw:id="(\d+)"/g)].map((m) => Number(m[1]));
      const id = Math.max(-1, ...ids) + 1;
      const initials = op.initials ?? op.author.split(/\s+/).map((w) => w[0] ?? "").join("").slice(0, 9).toUpperCase();
      const paras = op.text
        .split(/\n+/)
        .map((line) => `<w:p><w:r><w:t xml:space="preserve">${escapeText(line)}</w:t></w:r></w:p>`)
        .join("");
      const comment = `<w:comment w:id="${id}" w:author="${escapeAttr(op.author)}" w:date="${date}" w:initials="${escapeAttr(initials)}">${paras}</w:comment>`;
      pkg.write(part, appendComment(cx, comment));
      const splices: Splice[] = [
        { start: a.start, end: a.start, text: `<w:commentRangeStart w:id="${id}"/>` },
        { start: z.end, end: z.end, text: `<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>` },
      ];
      pkg.write(doc, applySplices(xml, splices));
      return `comment by ${op.author} on ${JSON.stringify(op.on)}: ${JSON.stringify(op.text)}`;
    }
  }
  throw new EditError(seen ? `"${op.on}" occurs ${seen} time${seen === 1 ? "" : "s"}; occurrence ${op.occurrence} does not exist` : `No paragraph contains "${op.on}"`);
}

export { attr };

/** comments.xml with one more comment at its end; an empty `<w:comments/>` is opened for it. */
function appendComment(xml: string, comment: string): string {
  const body = xml.trimEnd();
  if (body.endsWith("</w:comments>")) return `${body.slice(0, -"</w:comments>".length)}${comment}</w:comments>`;
  const at = body.lastIndexOf("<w:comments");
  if (at >= 0 && body.endsWith("/>") && body.indexOf(">", at) === body.length - 1) return `${body.slice(0, -2)}>${comment}</w:comments>`;
  return xml;
}

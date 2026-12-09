import {
  CommentRangeEnd,
  CommentRangeStart,
  CommentReference,
  DeletedTextRun,
  EndnoteReferenceRun,
  ExternalHyperlink,
  FootnoteReferenceRun,
  type ICommentOptions,
  InsertedTextRun,
  type IRunOptions,
  Paragraph,
  type ParagraphChild,
  TextRun,
} from "docx";
import { type ChangeKind, type DocumentComment, type DocumentSpec, type Inline, PALETTE, splitPlaceholders } from "@vatsonai/office-spec";

// Runs with their review marks: tracked insertions and deletions (w:ins,
// w:del), formatting changes (w:rPrChange), comment ranges, footnote and
// endnote marks. One `Review` per compile holds the counters, so revision ids
// are unique and a comment's range opens at its first anchored run and closes
// after its last one, across paragraphs.

/**
 * How a placeholder run looks: `[[x]]` as the request writes it, in bold dark red with no
 * shading, so it reads "fill me in" without a block of colour (7.8:1 on white). On the dark
 * table header it is light coral.
 */
export const PLACEHOLDER_RUN = { bold: true, color: PALETTE.placeholder } as const;

function placeholderLook(base: RunBase) {
  return { ...PLACEHOLDER_RUN, ...(base.color === PALETTE.onAccent ? { color: PALETTE.placeholderOnDark } : {}) };
}

/** Written for a change without a date, removed after packing: Word reads a change with no date as undated. */
export const NO_DATE = "1900-01-01T00:00:00Z";

/**
 * A spec date ("2026-11-21", "2026-11-21T10:30") as an xsd:dateTime, which
 * the w:date of a tracked change must be: a date alone becomes midnight UTC,
 * missing seconds become ":00".
 */
export function changeDate(date: string): string {
  if (/^\d{4}-\d{2}-\d{2}$/.test(date)) return `${date}T00:00:00Z`;
  return date.replace(/^(\d{4}-\d{2}-\d{2}T\d{2}:\d{2})(?=$|Z|[+-])/, "$1:00");
}

export interface RunBase {
  bold?: boolean;
  italics?: boolean;
  underline?: Record<string, never>;
  size?: number;
  color?: string;
}

export interface Change {
  kind: ChangeKind;
  author?: string;
  date?: string;
}

export interface ChangeAttributes {
  id: number;
  author: string;
  date: string;
}

/** Initials from a name: "Anna Kovács" gives "AK". */
export function initialsOf(name: string): string {
  return (
    name
      .split(/\s+/)
      .filter(Boolean)
      .map((w) => [...w][0]!.toUpperCase())
      .join("")
      .slice(0, 4) || "?"
  );
}

/** Revision ids start here, clear of the comment and bookmark ids (Word wants every annotation id unique). */
const REVISION_IDS = 100_000;

export class Review {
  private revision = REVISION_IDS;
  /** Comment anchors per id: counted in a first pass, then used to place the range ends. */
  private readonly total = new Map<string, number>();
  private readonly seen = new Map<string, number>();
  /** Numeric ids of a comment and its replies, by spec id. */
  private readonly ids = new Map<string, number[]>();
  readonly comments: ICommentOptions[] = [];
  counting = true;

  constructor(private readonly spec: Pick<DocumentSpec, "comments" | "trackChanges">) {
    let next = 0;
    for (const c of spec.comments ?? []) {
      const own = next++;
      const ids = [own];
      this.comments.push(this.comment(own, c));
      for (const r of c.replies ?? []) {
        const id = next++;
        ids.push(id);
        this.comments.push({ ...this.comment(id, { ...r, resolved: c.resolved }), parentId: own });
      }
      this.ids.set(c.id, ids);
    }
  }

  private comment(id: number, c: Pick<DocumentComment, "author" | "initials" | "date" | "text" | "resolved">): ICommentOptions {
    return {
      id,
      author: c.author,
      initials: c.initials ?? initialsOf(c.author),
      // The library dates an undated comment now; the stand-in is removed after packing, so output stays deterministic.
      date: new Date(c.date ?? NO_DATE),
      resolved: c.resolved || undefined,
      children: c.text.split(/\n+/).map((line) => new Paragraph({ children: [new TextRun(line)] })),
    };
  }

  /** Starts the real pass: the anchors were counted. */
  begin(): void {
    this.counting = false;
    this.revision = REVISION_IDS;
    this.seen.clear();
  }

  attributes(change: { author?: string; date?: string }): ChangeAttributes {
    return {
      id: ++this.revision,
      author: change.author ?? this.spec.trackChanges?.author ?? "",
      date: changeDate(change.date ?? this.spec.trackChanges?.date ?? NO_DATE),
    };
  }

  /** Wraps `children` in the range of comment `id` where this anchor is its first or last one. */
  anchor(id: string | undefined, children: ParagraphChild[]): ParagraphChild[] {
    if (!id) return children;
    const n = (this.seen.get(id) ?? 0) + 1;
    this.seen.set(id, n);
    if (this.counting) {
      this.total.set(id, n);
      return children;
    }
    const ids = this.ids.get(id) ?? [];
    const out: ParagraphChild[] = [];
    if (n === 1) out.push(...ids.map((c) => new CommentRangeStart(c)));
    out.push(...children);
    if (n === this.total.get(id)) {
      for (const c of ids) out.push(new CommentRangeEnd(c), new TextRun({ children: [new CommentReference(c)] }));
    }
    return out;
  }
}

/** A text run, an inserted run or a deleted run. */
function run(review: Review, options: IRunOptions & { text: string }, change?: Change): ParagraphChild {
  if (!change) return new TextRun(options);
  const attrs = review.attributes(change);
  return change.kind === "insert" ? new InsertedTextRun({ ...options, ...attrs }) : new DeletedTextRun({ ...options, ...attrs });
}

/** Runs of one text: every `[[x]]` becomes a marked `[[x]]` run, every "\n" a line break. */
export function textRuns(review: Review, text: string, base: RunBase = {}, change?: Change): ParagraphChild[] {
  return text.split(/\r?\n/).flatMap((line, i) => {
    const parts = splitPlaceholders(line)
      .filter((p) => p.text !== "")
      .map((p) => ({ ...base, text: p.text, ...(p.placeholder ? placeholderLook(base) : {}) }) as IRunOptions & { text: string });
    if (i > 0) {
      // The break rides the first run of the line; an empty line is a break on its own.
      if (parts.length === 0) parts.push({ ...base, text: "" });
      parts[0] = { ...parts[0]!, break: 1 };
    }
    return parts.map((options) => run(review, options, change));
  });
}

/** Link look: the theme's hyperlink colour and an underline. */
const LINK_RUN = { style: "Hyperlink" } as const;

/** Runs of inline content with their marks. `change` is the whole block's tracked change, when it has one. */
export function inlineRuns(review: Review, inline: Inline, change?: Change, base: RunBase = {}): ParagraphChild[] {
  if (typeof inline === "string") return textRuns(review, inline, base, change);
  return inline.flatMap((r) => {
    if (typeof r === "string") return textRuns(review, r, base, change);
    const own: Change | undefined = r.ins ? { kind: "insert", author: r.author, date: r.date } : r.del ? { kind: "delete", author: r.author, date: r.date } : undefined;
    const effective = change ?? own;
    const style = { ...base, bold: r.bold ?? base.bold, italics: r.italic ?? base.italics, ...(r.underline ? { underline: {} } : {}), ...(r.link ? LINK_RUN : {}) };
    // The formatting before the change: this run's, with what `was` names in place.
    const before = r.was && { bold: r.was.bold ?? style.bold, italics: r.was.italic ?? style.italics };
    const formatChange = before && !effective ? { ...review.attributes({ author: r.author, date: r.date }), ...(before.bold === undefined ? {} : { bold: before.bold }), ...(before.italics === undefined ? {} : { italics: before.italics }) } : undefined;
    const withFormat = formatChange ? { ...style, revision: formatChange } : style;
    const body = r.placeholder
      ? [run(review, { ...withFormat, text: `[[${r.text.replace(/^\[+|\]+$/g, "")}]]`, ...placeholderLook(style) }, effective)]
      : textRuns(review, r.text, withFormat, effective);
    const notes: ParagraphChild[] = [];
    if (r.footnote) notes.push(new FootnoteReferenceRun({ children: [new Paragraph({ style: "FootnoteText", children: textRuns(review, r.footnote) })] }));
    if (r.endnote) notes.push(new EndnoteReferenceRun({ children: [new Paragraph({ style: "EndnoteText", children: textRuns(review, r.endnote) })] }));
    const linked = r.link ? [new ExternalHyperlink({ link: r.link, children: body as TextRun[] })] : body;
    return review.anchor(r.comment, [...linked, ...notes]);
  });
}

/** The paragraph-mark change of a block with a whole-block change: `run` options of its Paragraph. */
export function paragraphMark(review: Review, change: Change | undefined): { insertion?: ChangeAttributes; deletion?: ChangeAttributes } | undefined {
  if (!change) return undefined;
  const attrs = review.attributes(change);
  return change.kind === "insert" ? { insertion: attrs } : { deletion: attrs };
}

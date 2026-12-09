import { PALETTE, type SlideSpec } from "@vatsonai/office-spec";
import { type Ctx, contentSlide, type Slide } from "./compile";
import { BOLD_WIDTH, mix, textHeight, textOn, textWidth } from "./layout";

// Structured slides: cards (risks, next steps, a summary, what worked and what
// did not) and a decision. Each card is a marker, a title and labelled facts
// ("Owner: Finance lead"), so a board slide carries who, what and when instead
// of thin bullets. Sizes come from one ladder per role and every card on a
// slide shares them.

type Box = { x: number; y: number; w: number; h: number };
type Card = Extract<SlideSpec, { kind: "cards" }>["cards"][number];

const GAP = 0.25;
const PAD = 0.25;
const BADGE = 0.46;
const TITLE_LADDER = [20, 18, 16, 14] as const;
const TEXT_LADDER = [16, 15, 14, 13, 12] as const;

const TONE_SIGN = { positive: "+", negative: "−", caution: "!" } as const;
const TONE_COLOR = { positive: PALETTE.positive, negative: PALETTE.negative, caution: PALETTE.caution } as const;

/** Marker colour and text for a card or column: the tone's sign, else its number. */
export function marker(tone: Card["tone"] | undefined, index: number, accent: string): { color: string; text: string } {
  if (tone && tone !== "neutral") return { color: TONE_COLOR[tone], text: TONE_SIGN[tone] };
  return { color: accent, text: String(index + 1) };
}

/** Status words that colour a Status field value. */
export function statusColor(value: string): string | undefined {
  const v = value.toLowerCase();
  if (/\b(done|complete|completed|on track|green|approved)\b/.test(v)) return PALETTE.positive;
  if (/\b(late|delayed|blocked|red|off track|overdue)\b/.test(v)) return PALETTE.negative;
  if (/\b(at risk|amber|pending|open|in progress)\b/.test(v)) return PALETTE.caution;
  return undefined;
}

/** Space between inline fields ("Owner: Ann    Due: 30 June"). */
const FIELD_SEP = "\u2003\u2003";

/** The fields as paragraphs: one per field, or one line for all of them in a list band. */
const fieldLines = (card: Card, inline = false) =>
  inline ? [{ text: (card.fields ?? []).map((f) => `${f.label}: ${f.value}`).join(FIELD_SEP) }] : (card.fields ?? []).map((f) => ({ text: `${f.label}: ${f.value}` }));

/** Height of one card's text block at the given sizes. */
function blockH(card: Card, w: number, titlePt: number, textPt: number, inline = false): number {
  let h = textHeight([{ text: card.title, bold: true }], w, titlePt, 0);
  if (card.body) h += 0.08 + textHeight([{ text: card.body }], w, textPt, 0);
  if (card.fields?.length) h += 0.12 + textHeight(fieldLines(card, inline), w, textPt, 0) + fieldLines(card, inline).length * 0.04;
  return h;
}

/** Row when 2-4 cards fit side by side at a readable size; a list of bands otherwise. */
export function cardLayout(cards: readonly Card[], area: { w: number; h: number }): "row" | "list" {
  if (cards.length > 4) return "list";
  const n = cards.length;
  const inner = (area.w - GAP * (n - 1)) / n - 2 * PAD;
  const tallest = Math.max(...cards.map((c) => BADGE + 0.2 + blockH(c, inner, 18, 14)));
  // A word wider than the card would break mid-word: list instead.
  const longest = Math.max(...cards.flatMap((c) => c.title.split(/\s+/).map((w) => textWidth(w, 18) * BOLD_WIDTH)));
  return tallest + 2 * PAD <= area.h && longest <= inner ? "row" : "list";
}

export function cardsSlide(ctx: Ctx, slide: Extract<SlideSpec, { kind: "cards" }>, path: string): Slide {
  const { g } = ctx;
  const s = contentSlide(ctx, slide.title, path);
  const area = { x: g.mx, y: g.bodyY, w: g.cw, h: g.bodyBottom - g.bodyY };
  const layout = slide.layout ?? cardLayout(slide.cards, area);
  // Unnumbered cards (team members, options) keep a badge only where a tone sets one.
  const badges = slide.numbered !== false || slide.cards.some((card) => card.tone && card.tone !== "neutral");
  const badgeOf = (card: Card, i: number) => (slide.numbered === false && !(card.tone && card.tone !== "neutral") ? undefined : marker(card.tone, i, ctx.c.accent));
  if (layout === "row") rowCards(ctx, s, slide.cards, area, path, badges, badgeOf);
  else listCards(ctx, s, slide.cards, area, path, badges, badgeOf);
  return s;
}

function badge(ctx: Ctx, s: Slide, x: number, y: number, m: { color: string; text: string }, size = BADGE) {
  s.addShape(ctx.pptx.ShapeType.ellipse, { x, y, w: size, h: size, fill: { color: m.color }, line: { color: m.color, width: 0 } });
  s.addText(m.text, { x, y, w: size, h: size, fontFace: ctx.headFont, fontSize: 16, bold: true, color: textOn(m.color), align: "center", valign: "middle", margin: 0, lang: ctx.lang });
}

/** Title, body and labelled fields of one card, top-down from `y`. */
function cardText(ctx: Ctx, s: Slide, card: Card, x: number, y: number, w: number, titlePt: number, textPt: number, inline = false) {
  const { c } = ctx;
  const th = textHeight([{ text: card.title, bold: true }], w, titlePt, 0);
  s.addText(card.title, { x, y, w, h: th, fontFace: ctx.headFont, fontSize: titlePt, bold: true, color: c.ink, valign: "top", margin: 0, lang: ctx.lang });
  y += th;
  if (card.body) {
    const bh = textHeight([{ text: card.body }], w, textPt, 0);
    s.addText(card.body, { x, y: y + 0.08, w, h: bh, fontFace: ctx.bodyFont, fontSize: textPt, color: mix(c.ink, c.paper, 0.15), valign: "top", margin: 0, lang: ctx.lang });
    y += 0.08 + bh;
  }
  if (card.fields?.length) {
    y += 0.12;
    const last = card.fields.length - 1;
    const runs = card.fields.flatMap((f, i) => [
      { text: `${f.label}: `, options: { bold: true, color: c.muted, breakLine: false } },
      { text: f.value, options: { color: (/^status$/i.test(f.label) && statusColor(f.value)) || c.ink, bold: /^status$/i.test(f.label) && Boolean(statusColor(f.value)), breakLine: !inline && i < last, paraSpaceAfter: 3 } },
      ...(inline && i < last ? [{ text: FIELD_SEP, options: { breakLine: false } }] : []),
    ]);
    const fh = textHeight(fieldLines(card, inline), w, textPt, 0) + fieldLines(card, inline).length * 0.04;
    s.addText(runs, { x, y, w, h: fh, fontFace: ctx.bodyFont, fontSize: textPt, valign: "top", margin: 0, lang: ctx.lang });
  }
}

type BadgeOf = (card: Card, i: number) => { color: string; text: string } | undefined;

function rowCards(ctx: Ctx, s: Slide, cards: readonly Card[], area: Box, path: string, badges: boolean, badgeOf: BadgeOf) {
  const { c } = ctx;
  const n = cards.length;
  const cardW = (area.w - GAP * (n - 1)) / n;
  const inner = cardW - 2 * PAD;
  const head = badges ? BADGE + 0.2 : 0;
  const fits = (tp: number, xp: number) => cards.every((card) => head + blockH(card, inner, tp, xp) + 2 * PAD <= area.h * 0.9);
  const titlePt = TITLE_LADDER.find((tp) => fits(tp, Math.min(tp - 2, TEXT_LADDER[0]))) ?? TITLE_LADDER[TITLE_LADDER.length - 1];
  const textPt = TEXT_LADDER.find((xp) => xp <= titlePt - 2 && fits(titlePt, xp)) ?? TEXT_LADDER[TEXT_LADDER.length - 1];
  const contentH = Math.max(...cards.map((card) => head + blockH(card, inner, titlePt, textPt)));
  if (contentH + 2 * PAD > area.h) ctx.warn(`${path}.cards`, "Cards do not fit the slide; cut words or use fewer fields");
  // Cards fill at least half the body and sit in its middle.
  const cardH = Math.min(area.h, Math.max(contentH + 2 * PAD, area.h * 0.55));
  const top = area.y + (area.h - cardH) / 2;
  cards.forEach((card, i) => {
    const x = area.x + i * (cardW + GAP);
    s.addShape(ctx.pptx.ShapeType.rect, { x, y: top, w: cardW, h: cardH, fill: { color: mix(c.accent, c.paper, 0.92) }, line: { color: mix(c.accent, c.paper, 0.92), width: 0 } });
    const m = badgeOf(card, i);
    if (m) badge(ctx, s, x + PAD, top + PAD, m);
    cardText(ctx, s, card, x + PAD, top + PAD + head, inner, titlePt, textPt);
  });
}

function listCards(ctx: Ctx, s: Slide, cards: readonly Card[], area: Box, path: string, badges: boolean, badgeOf: BadgeOf) {
  const { c } = ctx;
  const n = cards.length;
  const gap = 0.16;
  const textX = badges ? PAD + BADGE + 0.25 : PAD;
  const inner = area.w - textX - PAD;
  const bandH = (tp: number, xp: number) => cards.map((card) => Math.max(badges ? BADGE : 0, blockH(card, inner, tp, xp, true)) + 2 * 0.14);
  const total = (tp: number, xp: number) => bandH(tp, xp).reduce((a, b) => a + b, 0) + gap * (n - 1);
  const titlePt = TITLE_LADDER.find((tp) => total(tp, Math.min(tp - 2, TEXT_LADDER[0])) <= area.h) ?? TITLE_LADDER[TITLE_LADDER.length - 1];
  const textPt = TEXT_LADDER.find((xp) => xp <= titlePt - 2 && total(titlePt, xp) <= area.h) ?? TEXT_LADDER[TEXT_LADDER.length - 1];
  const heights = bandH(titlePt, textPt);
  const sum = heights.reduce((a, b) => a + b, 0) + gap * (n - 1);
  if (sum > area.h + 0.01) ctx.warn(`${path}.cards`, "Cards do not fit the slide; cut words, drop fields or split the slide");
  // Short lists get more air between bands (up to 0.35 in) and sit in the middle of the body.
  const spread = n > 1 ? Math.min(0.35, gap + Math.max(0, area.h * 0.8 - sum) / (n - 1)) : gap;
  const groupH = heights.reduce((a, b) => a + b, 0) + spread * (n - 1);
  let y = area.y + Math.max(0, (area.h - groupH) / 2);
  cards.forEach((card, i) => {
    const h = heights[i]!;
    s.addShape(ctx.pptx.ShapeType.rect, { x: area.x, y, w: area.w, h, fill: { color: mix(c.accent, c.paper, 0.94) }, line: { color: mix(c.accent, c.paper, 0.94), width: 0 } });
    const m = badgeOf(card, i);
    if (m) badge(ctx, s, area.x + PAD, y + (h - BADGE) / 2, m);
    const th = blockH(card, inner, titlePt, textPt, true);
    cardText(ctx, s, card, area.x + textX, y + (h - th) / 2, inner, titlePt, textPt, true);
    y += h + spread;
  });
}

const ASK_LADDER = [28, 24, 22, 20] as const;
const FIELD_PT = 18;

/**
 * The decision slide: what the audience is asked to decide, large, in a panel
 * with an accent bar; under it one labelled line per fact (cost, impact,
 * recommendation, owner, date), the labels in one aligned column.
 */
export function decisionSlide(ctx: Ctx, slide: Extract<SlideSpec, { kind: "decision" }>, path: string): Slide {
  const { g, c } = ctx;
  const s = contentSlide(ctx, slide.title, path);
  const area: Box = { x: g.mx, y: g.bodyY, w: g.cw, h: g.bodyBottom - g.bodyY };
  const inner = area.w - 0.12 - 2 * 0.35;
  const askPt = ASK_LADDER.find((pt) => textHeight([{ text: slide.ask, bold: true }], inner, pt, 0) <= 1.3) ?? ASK_LADDER[ASK_LADDER.length - 1];
  const askH = textHeight([{ text: slide.ask, bold: true }], inner, askPt, 0);
  // Labels are bold and LibreOffice sets them a little wider than the estimate: keep a clear gutter.
  const labelW = Math.max(...slide.fields.map((f) => textWidth(f.label, FIELD_PT) * BOLD_WIDTH)) * 1.1 + 0.4;
  const valueW = inner - labelW;
  const rowH = slide.fields.map((f) => Math.max(textHeight([{ text: f.value }], valueW, FIELD_PT, 0), (FIELD_PT * 1.25) / 72) + 0.16);
  const fieldsH = rowH.reduce((a, b) => a + b, 0);
  const panelH = 0.35 + askH + 0.3 + fieldsH + 0.25;
  if (panelH > area.h) ctx.warn(`${path}.fields`, "The decision does not fit the slide; shorten the ask or the fields");
  const top = area.y + Math.max(0, (area.h - panelH) / 2);
  s.addShape(ctx.pptx.ShapeType.rect, { x: area.x, y: top, w: area.w, h: Math.min(panelH, area.h), fill: { color: mix(c.accent, c.paper, 0.93) }, line: { color: mix(c.accent, c.paper, 0.93), width: 0 } });
  s.addShape(ctx.pptx.ShapeType.rect, { x: area.x, y: top, w: 0.12, h: Math.min(panelH, area.h), fill: { color: c.accent }, line: { color: c.accent, width: 0 } });
  const x = area.x + 0.12 + 0.35;
  s.addText(slide.ask, { x, y: top + 0.35, w: inner, h: askH, fontFace: ctx.headFont, fontSize: askPt, bold: true, color: c.accent, valign: "top", margin: 0, lang: ctx.lang });
  let y = top + 0.35 + askH + 0.3;
  slide.fields.forEach((f, i) => {
    s.addShape(ctx.pptx.ShapeType.line, { x, y, w: inner, h: 0, line: { color: mix(c.ink, c.paper, 0.8), width: 0.75 } });
    s.addText(f.label, { x, y: y + 0.08, w: labelW, h: rowH[i]! - 0.08, fontFace: ctx.bodyFont, fontSize: FIELD_PT, bold: true, color: c.muted, valign: "top", margin: 0, lang: ctx.lang });
    s.addText(f.value, { x: x + labelW, y: y + 0.08, w: valueW, h: rowH[i]! - 0.08, fontFace: ctx.bodyFont, fontSize: FIELD_PT, color: c.ink, valign: "top", margin: 0, lang: ctx.lang });
    y += rowH[i]!;
  });
  return s;
}

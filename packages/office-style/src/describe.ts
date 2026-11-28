import type { StyleProfile, TextStyle } from "./profile";

// describeStyle: a StyleProfile as short plain-English rules a model can
// follow while it writes. Look first (what the template gives the file when it
// is passed as `template`), then writing. At most `maxLines` lines (default 25);
// a profile with little text gets fewer writing rules, never invented ones.

export interface DescribeOptions {
  maxLines?: number;
}

const pt = (n: number | null) => (n === null ? "" : `${Number.isInteger(n) ? n : n.toFixed(1)} pt`);
const color = (c: string | null) => (c ? `#${c}` : "");

function styleLine(label: string, s: TextStyle): string {
  const parts = [s.font, pt(s.sizePt), s.bold ? "bold" : "", s.italic ? "italic" : "", s.allCaps ? "all caps" : "", color(s.color)].filter(Boolean);
  return `${label}: ${parts.join(", ")}.`;
}

export function describeStyle(profile: StyleProfile, opts: DescribeOptions = {}): string[] {
  const max = opts.maxLines ?? 25;
  const look: string[] = [];
  const t = profile.theme;
  if (t) {
    const fonts = [t.fonts.major && `headings ${t.fonts.major}`, t.fonts.minor && `body ${t.fonts.minor}`].filter(Boolean).join(", ");
    const accents = [t.colors.accent1, t.colors.accent2, t.colors.accent3].filter(Boolean).map((c) => `#${c}`);
    if (fonts) look.push(`Theme fonts: ${fonts}.`);
    if (accents.length) look.push(`Theme accent colours: ${accents.join(", ")}.`);
  }
  const d = profile.document;
  if (d) {
    if (d.page) {
      const m = d.page.marginsMm;
      look.push(`Page: ${d.page.size} ${d.page.orientation}, margins ${m.top}/${m.right}/${m.bottom}/${m.left} mm (top/right/bottom/left).`);
    }
    if (d.body) look.push(styleLine("Body text", d.body));
    for (const s of d.styles.filter((s) => /^(title|heading[123])$/.test(s.role))) look.push(styleLine(s.role === "title" ? "Title" : `Heading ${s.role.slice(-1)}`, s));
    if (d.header) look.push(`Header: "${d.header.pattern}".`);
    if (d.footer) look.push(`Footer: "${d.footer.pattern}".`);
    if (d.table) look.push(`Tables: ${[d.table.style && `style ${d.table.style}`, d.table.headerFill && `header fill #${d.table.headerFill}`, d.table.borders && `borders: ${d.table.borders}`].filter(Boolean).join(", ") || "plain"}.`);
    if (d.lists.bullet) look.push(`Bullets: "${d.lists.bullet.text}"${d.lists.bullet.color ? ` in #${d.lists.bullet.color}` : ""}.`);
    if (d.lists.number) look.push(`Numbered lists: "${d.lists.number.text}" (${d.lists.number.format}).`);
  }
  const k = profile.deck;
  if (k) {
    look.push(`Slides: ${k.slideSize.aspect} (${k.slideSize.widthIn} x ${k.slideSize.heightIn} in), ${k.backgroundKind === "solid" && k.background ? `background #${k.background}` : `${k.backgroundKind} background`}, text ${color(k.text) || "default"}.`);
    if (k.title) look.push(styleLine("Slide titles", k.title));
    if (k.body) look.push(styleLine("Slide body", k.body));
    const names = k.layouts.map((l) => l.name).filter(Boolean);
    if (names.length) look.push(`Layouts: ${names.slice(0, 8).join(", ")}${names.length > 8 ? ", ..." : ""}.`);
  }
  const b = profile.workbook;
  if (b) {
    if (b.defaultFont.name) look.push(`Cells: ${[b.defaultFont.name, pt(b.defaultFont.sizePt)].filter(Boolean).join(" ")}.`);
    if (b.headerRow) look.push(`Header row: ${[b.headerRow.bold && "bold", b.headerRow.fontColor && `text #${b.headerRow.fontColor}`, b.headerRow.fill && `fill #${b.headerRow.fill}`, b.headerRow.border && `${b.headerRow.border} border`].filter(Boolean).join(", ") || "plain"}.`);
    if (b.numberFormats.length) look.push(`Number formats in use: ${b.numberFormats.slice(0, 4).join("  ")}.`);
    if (b.columnWidths) look.push(`Column widths: about ${b.columnWidths.median} characters (${b.columnWidths.min} to ${b.columnWidths.max}).`);
  }

  const w = profile.writing;
  const write: string[] = [`Write in ${w.lang === "und" ? "the language of the file" : w.lang}.`];
  if (w.sentenceWords && w.sentences >= 5) {
    write.push(`Sentences: about ${Math.round(w.sentenceWords.mean)} words on average (median ${w.sentenceWords.median}); keep them under ${Math.max(w.sentenceWords.p90, 12)} words.`);
  }
  if (w.passiveShare !== null && w.sentences >= 5) {
    write.push(w.passiveShare <= 0.15 ? "Use the active voice." : `Passive voice is common here (${Math.round(w.passiveShare * 100)}% of sentences); it is fine where the actor does not matter.`);
  }
  if (w.register) {
    const r = w.register;
    const voice: string[] = [];
    if (r.we >= 3) voice.push('the writer is "we"');
    if (r.you >= 3) voice.push('the reader is "you"');
    if (r.i < 0.5) voice.push('no "I"');
    if (r.contractions < 1) voice.push("no contractions");
    if (r.formalMarkers >= 2) voice.push("formal wording (shall, therefore)");
    write.push(`Tone: ${r.tone}${voice.length ? `; ${voice.join(", ")}` : ""}.`);
  }
  if (w.headings.case && w.headings.case !== "mixed") {
    const how = { sentence: "sentence case (only the first word and names capitalised)", title: "title case (main words capitalised)", upper: "upper case" }[w.headings.case];
    write.push(`Headings in ${how}${w.headings.endPunctuation ? ", ending with a full stop or colon" : ", no full stop"}.`);
  }
  if (profile.document?.numberedHeadings) {
    write.push("The template numbers headings itself; do not type numbers in heading text.");
  } else if (w.headings.numbering !== "none") {
    write.push(`Number the headings (${{ decimal: "1, 2, 3", outline: "1, 1.1, 1.2", roman: "I, II, III", letter: "A, B, C" }[w.headings.numbering]}).`);
  }
  if (w.bullets.count >= 3 && w.bullets.form && w.bullets.form !== "mixed") {
    const end = w.bullets.endPunctuation === "period" ? "ending with a full stop" : w.bullets.endPunctuation === "none" ? "without end punctuation" : w.bullets.endPunctuation === "semicolon" ? "ending with a semicolon or comma" : "";
    write.push(`Bullets are ${w.bullets.form === "fragment" ? "short fragments" : "full sentences"}${w.bullets.meanWords ? ` of about ${Math.round(w.bullets.meanWords)} words` : ""}${end ? `, ${end}` : ""}.`);
  }
  if (w.terms && w.terms.length) write.push(`Terms this file uses: ${w.terms.slice(0, 8).map((t) => t.term).join(", ")}.`);
  if (w.dateFormats.length) write.push(`Dates like: ${w.dateFormats.slice(0, 2).join(", ")}.`);
  if (w.numberFormats.length) write.push(`Numbers like: ${w.numberFormats.slice(0, 3).join(", ")}.`);
  if (w.avoid.length) write.push(`Do not use: ${w.avoid.join(", ")}.`);

  // Writing rules are what a model can act on; look lines give way first.
  const room = Math.max(0, max - write.length);
  return [...look.slice(0, room), ...write].slice(0, max);
}

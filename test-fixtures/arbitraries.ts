import fc from "fast-check";
import type { DeckSpecInput, DocumentSpecInput, WorkbookSpecInput } from "../packages/office-spec/src/index.ts";

// fast-check generators for the three specs, for the property tests and the
// Office open check. They aim at the edges a model's output can reach:
// unicode in every script (right to left too), emoji and combining marks,
// control characters, very long text, empty and deep structures, sheet names
// that need quoting, and cell references at the edges of the grid. Specs the
// parser rejects are fine: the property is that nothing throws and what
// compiles is a valid file. Not published.

const RTL = ["مرحبا بالعالم", "שלום עולם", "سلام دنیا", "ܫܠܡܐ"];
const SCRIPTS = ["Árvíztűrő tükörfúrógép", "Příliš žluťoučký kůň", "Zażółć gęślą jaźń", "Съешь же ещё", "日本語のテキスト", "한국어 텍스트", "ไทย", "हिन्दी", "Ελληνικά"];
const EMOJI = ["👍", "👨‍👩‍👧‍👦", "🇭🇺", "🏳️‍🌈", "é", "‍", "\u{1F9D1}\u{1F3FD}‍\u{1F4BB}"];
const AWKWARD = ["", " ", "  leading and trailing  ", "a&b<c>d\"e'f", "]]>", "<![CDATA[x]]>", "=1+1", "+48 123", "-", "'quoted'", "x\ny", "tab\there", "\u0000nul", "\u0007bell", "\u000bvt", "￾", "\ud800lone", "&amp;", "{{x}}", "[[Name]]", "100%", "1e308", "0x1F"];

/** Text from every corner of unicode, at most `max` characters long (and at least `min`). */
export function text(min = 0, max = 200): fc.Arbitrary<string> {
  const piece = fc.oneof(
    { weight: 4, arbitrary: fc.string({ maxLength: 20 }) },
    { weight: 2, arbitrary: fc.string({ unit: "grapheme", maxLength: 12 }) },
    { weight: 1, arbitrary: fc.string({ unit: "binary", maxLength: 8 }) },
    { weight: 2, arbitrary: fc.constantFrom(...RTL, ...SCRIPTS) },
    { weight: 1, arbitrary: fc.constantFrom(...EMOJI) },
    { weight: 1, arbitrary: fc.constantFrom(...AWKWARD) },
  );
  return fc
    .array(piece, { maxLength: 8 })
    .map((parts) => parts.join(" "))
    .map((s) => (s.length > max ? s.slice(0, max) : s))
    .filter((s) => s.length >= min);
}

/** Text that is sometimes very long (thousands of characters). */
export function longText(max: number): fc.Arbitrary<string> {
  return fc.oneof({ weight: 5, arbitrary: text(1, Math.min(max, 200)) }, { weight: 1, arbitrary: fc.constantFrom("Lorem ipsum dolor sit amet. ".repeat(Math.ceil(max / 28)).slice(0, max)) });
}

const COLS = ["A", "B", "C", "Z", "AA", "AZ", "ZZ", "XFC", "XFD"];
const ROWS = [1, 2, 3, 10, 999, 1048575, 1048576];

function colName(n: number): string {
  let s = "";
  for (let c = n; c > 0; c = Math.floor((c - 1) / 26)) s = String.fromCharCode(65 + ((c - 1) % 26)) + s;
  return s;
}

/** A cell reference, often at the edges of the 16384 x 1048576 grid. */
export const cellRef: fc.Arbitrary<string> = fc.oneof(
  { weight: 3, arbitrary: fc.tuple(fc.integer({ min: 1, max: 30 }), fc.integer({ min: 1, max: 60 })).map(([c, r]) => `${colName(c)}${r}`) },
  { weight: 1, arbitrary: fc.tuple(fc.constantFrom(...COLS), fc.constantFrom(...ROWS)).map(([c, r]) => `${c}${r}`) },
);

/** Sheet names Excel accepts but that need care: spaces, apostrophes inside, unicode, 31 characters. */
export const sheetName: fc.Arbitrary<string> = fc.oneof(
  fc.constantFrom("Sheet1", "Plan 2027", "It's mine", "Ár és költség", "Données", "数据", "مبيعات", "x".repeat(31), "A1", "R1C1", "TRUE", "1", "Sheet 1 (2)", "#REF", "a.b", "🙂 sales", "History", "History2"),
  fc.string({ minLength: 1, maxLength: 31 }),
);

const NUMBERS = fc.oneof(
  fc.integer({ min: -1_000_000, max: 1_000_000 }),
  fc.double({ noNaN: true, noDefaultInfinity: true, min: -1e15, max: 1e15 }),
  fc.constantFrom(0, -0, 1e-300, 1.7976931348623157e308, -1.7976931348623157e308, 2 ** 53, 0.1 + 0.2, 45658.5),
);

const cellValue = fc.oneof({ weight: 3, arbitrary: text(0, 120) }, { weight: 3, arbitrary: NUMBERS }, { weight: 1, arbitrary: fc.boolean() }, { weight: 1, arbitrary: fc.constant(null) });

/** A merge of a few cells, as a heading over columns would use. */
const smallMerge: fc.Arbitrary<string> = fc
  .tuple(fc.integer({ min: 1, max: 20 }), fc.integer({ min: 1, max: 60 }), fc.integer({ min: 0, max: 4 }), fc.integer({ min: 0, max: 2 }))
  .filter(([, , w, h]) => w + h > 0)
  .map(([c, r, w, h]) => `${colName(c)}${r}:${colName(c + w)}${r + h}`);

function quoteSheet(name: string): string {
  return `'${name.replace(/'/g, "''")}'`;
}

function formula(sheets: readonly string[]): fc.Arbitrary<string> {
  const ref = fc.tuple(fc.option(fc.constantFrom(...sheets), { nil: undefined }), cellRef, fc.option(cellRef, { nil: undefined })).map(
    ([sheet, a, b]) => `${sheet ? `${quoteSheet(sheet)}!` : ""}${a}${b ? `:${b}` : ""}`,
  );
  return fc.oneof(
    ref.map((r) => `=SUM(${r})`),
    fc.tuple(ref, ref).map(([a, b]) => `=${a.split(":")[0]}+${b.split(":")[0]}`),
    ref.map((r) => `=IFERROR(AVERAGE(${r}),0)`),
    fc.constantFrom("=1/0", "=NA()", "=TODAY()", '="a"&"b"', "=ROUND(PI(),2)", "=XFD1048576", "=$A$1*2", "=SUM(A:A)", "=SUM(1:1)", "=1+", "=FOO(1)", "=A1", "==1"),
  );
}

const numFmt = fc.constantFrom("0", "0.00", "#,##0", '#,##0 "Ft"', "0%", "0.0%", "yyyy-mm-dd", "yyyy.mm.dd.", '"$"#,##0.00', "[Red]-0.00", "@", "General", "dd/mm/yyyy hh:mm");

/** A WorkbookSpec input: 1 to 4 sheets with cells, tables, merges, charts and names. */
export const workbookSpec: fc.Arbitrary<WorkbookSpecInput> = fc
  .uniqueArray(sheetName, { minLength: 1, maxLength: 4, selector: (s) => s.toLowerCase() })
  .chain((names) =>
    fc.record(
      {
        locale: fc.constantFrom("en-US", "en-GB", "hu-HU", "de-DE", "cs-CZ", "pl-PL", "ar-SA", "he-IL", "ja-JP", "fr-FR"),
        title: fc.option(text(0, 120), { nil: undefined }),
        accounting: fc.option(fc.boolean(), { nil: undefined }),
        names: fc.option(
          fc.uniqueArray(
            fc.record({
              name: fc.constantFrom("Rate", "Growth_rate", "Total.2027", "Árfolyam", "A1", "R", "_x", "Sales"),
              ref: fc.tuple(fc.constantFrom(...names), cellRef).map(([s, c]) => `${quoteSheet(s)}!$${c.replace(/(\d+)$/, "$$$1")}`),
            }),
            { maxLength: 3, selector: (n) => n.name.toLowerCase() },
          ),
          { nil: undefined },
        ),
        sheets: fc.tuple(
          ...names.map((name) =>
            fc.record(
              {
                name: fc.constant(name),
                title: fc.option(fc.oneof(text(1, 120), fc.constant(false as const)), { nil: undefined }),
                freeze: fc.option(fc.record({ rows: fc.integer({ min: 0, max: 5 }), cols: fc.integer({ min: 0, max: 3 }) }), { nil: undefined }),
                cells: fc.uniqueArray(
                  fc.oneof(
                    fc.record({ ref: cellRef, value: cellValue, style: fc.option(fc.record({ numFmt, bold: fc.boolean(), wrap: fc.boolean() }), { nil: undefined }) }, { requiredKeys: ["ref", "value"] }),
                    fc.record({ ref: cellRef, formula: formula(names), role: fc.constantFrom("calc", "total", "link") }),
                    fc.record({ ref: cellRef, value: NUMBERS, role: fc.constant("input"), note: text(1, 300) }),
                  ),
                  { maxLength: 30, selector: (c) => c.ref },
                ),
                merges: fc.option(fc.array(fc.oneof({ weight: 4, arbitrary: smallMerge }, { weight: 1, arbitrary: fc.tuple(cellRef, cellRef).map(([a, b]) => `${a}:${b}`) }), { maxLength: 3 }), { nil: undefined }),
                tables: fc.option(
                  fc.array(
                    fc.integer({ min: 1, max: 5 }).chain((n) =>
                      fc.record({
                        at: fc.constantFrom("A40", "H2", "B70"),
                        columns: fc.uniqueArray(fc.record({ header: text(1, 40), numFmt: fc.option(numFmt, { nil: undefined }), total: fc.option(fc.constantFrom("sum", "average", "count", "none"), { nil: undefined }) }), { minLength: n, maxLength: n, selector: (c) => c.header.toLowerCase() }),
                        rows: fc.array(fc.array(cellValue, { minLength: n, maxLength: n }), { maxLength: 12 }),
                        totalsRow: fc.option(fc.boolean(), { nil: undefined }),
                      }),
                    ),
                    { maxLength: 1 },
                  ),
                  { nil: undefined },
                ),
                charts: fc.option(
                  fc.array(
                    fc.record({
                      type: fc.constantFrom("column", "bar", "line", "area", "pie", "doughnut", "scatter"),
                      title: fc.option(text(0, 80), { nil: undefined }),
                      anchor: fc.constantFrom("J2", "A30", "E5"),
                      categories: fc.option(fc.constant(`${quoteSheet(name)}!A2:A6`), { nil: undefined }),
                      series: fc.array(fc.record({ name: fc.option(text(0, 40), { nil: undefined }), values: fc.constantFrom(`${quoteSheet(name)}!B2:B6`, `${quoteSheet(names[0]!)}!C2:C6`, "B2:B6") }), { minLength: 1, maxLength: 3 }),
                    }),
                    { maxLength: 2 },
                  ),
                  { nil: undefined },
                ),
              },
              { requiredKeys: ["name", "cells"] },
            ),
          ),
        ),
      },
      { requiredKeys: ["sheets"] },
    ),
  ) as fc.Arbitrary<WorkbookSpecInput>;

const bullet = fc.oneof(text(1, 400), fc.record({ text: text(1, 400), level: fc.integer({ min: 0, max: 2 }) }));
const title = text(1, 120);

const TINY_PNG = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGP4z8DwHwAFAAH/iZk9HQAAAABJRU5ErkJggg==";

const slide = fc.oneof(
  fc.record({ kind: fc.constant("title" as const), title, subtitle: fc.option(text(1, 400), { nil: undefined }) }),
  fc.record({ kind: fc.constant("section" as const), title }),
  fc.record({ kind: fc.constant("bullets" as const), title, bullets: fc.array(bullet, { minLength: 1, maxLength: 10 }) }),
  fc.record({ kind: fc.constant("twoColumn" as const), title, left: fc.record({ heading: fc.option(text(0, 80), { nil: undefined }), bullets: fc.array(bullet, { minLength: 1, maxLength: 8 }) }), right: fc.record({ bullets: fc.array(bullet, { minLength: 1, maxLength: 8 }) }) }),
  fc.integer({ min: 1, max: 8 }).chain((n) =>
    fc.record({ kind: fc.constant("table" as const), title, columns: fc.array(text(0, 60), { minLength: n, maxLength: n }), rows: fc.array(fc.array(fc.oneof(text(0, 120), NUMBERS, fc.constant(null)), { minLength: n, maxLength: n }), { minLength: 1, maxLength: 15 }) }),
  ),
  fc.integer({ min: 1, max: 24 }).chain((n) =>
    fc.record({
      kind: fc.constant("chart" as const),
      title,
      chart: fc.record({
        type: fc.constantFrom("column", "bar", "line", "area", "pie", "doughnut"),
        stacked: fc.option(fc.boolean(), { nil: undefined }),
        showValues: fc.option(fc.boolean(), { nil: undefined }),
        categories: fc.array(text(0, 60), { minLength: n, maxLength: n }),
        series: fc.array(fc.record({ name: text(1, 60), values: fc.array(fc.option(NUMBERS, { nil: null }), { minLength: n, maxLength: n }) }), { minLength: 1, maxLength: 6 }),
      }),
    }),
  ),
  fc.record({ kind: fc.constant("stat" as const), title, stats: fc.array(fc.record({ value: text(1, 16), caption: text(1, 120) }), { minLength: 1, maxLength: 4 }) }),
  fc.record({ kind: fc.constant("imageText" as const), title, image: fc.constant({ src: TINY_PNG, alt: "dot" }), body: fc.option(text(1, 400), { nil: undefined }) }),
  fc.record({ kind: fc.constant("timeline" as const), title, steps: fc.array(fc.record({ label: text(1, 24), title: text(1, 60), body: fc.option(text(0, 160), { nil: undefined }) }), { minLength: 2, maxLength: 6 }) }),
  fc.record({ kind: fc.constant("closing" as const), title, contact: fc.option(text(0, 200), { nil: undefined }) }),
);

/** A DeckSpec input with 1 to `maxSlides` slides of every kind. */
export function deckSpec(maxSlides = 12): fc.Arbitrary<DeckSpecInput> {
  return fc.record(
    {
      title: text(1, 200),
      lang: fc.constantFrom("en-US", "hu-HU", "ar-SA", "he-IL", "ja-JP", "de-DE"),
      aspect: fc.constantFrom("16:9", "4:3"),
      footer: fc.option(text(0, 120), { nil: undefined }),
      slideNumbers: fc.boolean(),
      slides: fc.array(slide, { minLength: 1, maxLength: maxSlides }),
    },
    { requiredKeys: ["title", "slides"] },
  ) as fc.Arbitrary<DeckSpecInput>;
}

const run = fc.oneof(text(1, 400), fc.record({ text: text(1, 400), bold: fc.option(fc.boolean(), { nil: undefined }), italic: fc.option(fc.boolean(), { nil: undefined }), placeholder: fc.option(fc.boolean(), { nil: undefined }) }));
const inline = fc.oneof(longText(4000).filter((s) => s.length > 0), fc.array(run, { minLength: 1, maxLength: 6 }));

const block = fc.oneof(
  fc.record({ kind: fc.constant("heading" as const), level: fc.constantFrom(1 as const, 2 as const, 3 as const), text: text(1, 200) }),
  fc.record({ kind: fc.constant("paragraph" as const), text: inline, align: fc.option(fc.constantFrom("left", "center", "right", "justify"), { nil: undefined }) }),
  fc.record({ kind: fc.constant("list" as const), style: fc.constantFrom("bullet", "number"), items: fc.array(fc.oneof(inline, fc.record({ text: inline, level: fc.integer({ min: 0, max: 1 }) })), { minLength: 1, maxLength: 12 }) }),
  fc.integer({ min: 1, max: 12 }).chain((n) =>
    fc.record({ kind: fc.constant("table" as const), columns: fc.array(text(1, 120), { minLength: n, maxLength: n }), rows: fc.array(fc.array(fc.oneof(text(0, 300), NUMBERS, fc.constant(null)), { minLength: n, maxLength: n }), { minLength: 1, maxLength: 20 }), caption: fc.option(text(0, 200), { nil: undefined }) }),
  ),
  fc.constant({ kind: "pageBreak" as const }),
);

/** A DocumentSpec input with up to `maxBlocks` blocks. */
export function documentSpec(maxBlocks = 25): fc.Arbitrary<DocumentSpecInput> {
  return fc.record(
    {
      lang: fc.constantFrom("en-US", "en-GB", "hu-HU", "ar-SA", "he-IL", "ja-JP"),
      title: text(1, 200),
      subtitle: fc.option(text(0, 300), { nil: undefined }),
      header: fc.option(text(0, 200), { nil: undefined }),
      footer: fc.option(text(0, 200), { nil: undefined }),
      pageNumbers: fc.constantFrom("pageOfTotal", "page", "none"),
      page: fc.record({ size: fc.constantFrom("A4", "Letter"), orientation: fc.constantFrom("portrait", "landscape") }),
      blocks: fc.array(block, { minLength: 1, maxLength: maxBlocks }),
    },
    { requiredKeys: ["title", "blocks"] },
  ) as fc.Arbitrary<DocumentSpecInput>;
}

/** Large, fixed specs: a 10 000-row table, 60 slides (the spec's limit), 200 slides (over it), 1 500 blocks with nested lists. */
export function largeSpecs(): { workbook: WorkbookSpecInput; deck60: DeckSpecInput; deck200: DeckSpecInput; document: DocumentSpecInput } {
  const rows = Array.from({ length: 10_000 }, (_, i) => [`Item ${i + 1} ${SCRIPTS[i % SCRIPTS.length]}`, i * 1.5, { formula: `B${i + 2}*2` }]);
  const deckSlides = (n: number) => Array.from({ length: n }, (_, i) => ({ kind: "bullets" as const, title: `Slide ${i + 1} ${RTL[i % RTL.length]}`, bullets: [`Point ${i} ${EMOJI[i % EMOJI.length]}`, { text: "Nested", level: 2 }] }));
  return {
    workbook: { title: "Large", sheets: [{ name: "Data", title: false, cells: [], tables: [{ at: "A1", columns: [{ header: "Item" }, { header: "Amount", numFmt: "#,##0.00", total: "sum" }, { header: "Double", total: "sum" }], rows, totalsRow: true }] }] },
    deck60: { title: "Sixty slides", slides: deckSlides(60) },
    deck200: { title: "Two hundred slides", slides: deckSlides(200) },
    document: {
      title: "Large document",
      blocks: Array.from({ length: 1500 }, (_, i) =>
        i % 3 === 0 ? { kind: "heading" as const, level: ((i % 9) / 3 + 1) as 1 | 2 | 3, text: `Part ${i}` } : i % 3 === 1 ? { kind: "list" as const, style: "number" as const, items: Array.from({ length: 6 }, (_, j) => ({ text: `Item ${j} ${SCRIPTS[j]}`, level: j % 2 })) } : { kind: "paragraph" as const, text: `${RTL[i % RTL.length]} ${"text ".repeat(40)}` },
      ),
    },
  };
}

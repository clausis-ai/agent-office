// Office file scorecard: every brief's hand-written spec goes through the
// pipeline the eve tools use (parse, compile, recalculate, render with
// LibreOffice, scan the PDF with Poppler) and is scored on what a reader of
// the file would notice. No model is called.
//
//   node scripts/scorecard/run.ts [--out table.md] [--pngs dir] [--only id,id] [--seeded]
//
// --seeded scores briefs with planted defects instead (seeded.ts); every one
// of them must fail, so that run must exit 1.
// Exit code 1 when any brief fails a gate, 2 when LibreOffice or Poppler is
// missing (the layout scans need them).

import { mkdir, writeFile } from "node:fs/promises";
import { join } from "node:path";

import {
  buildDocument,
  deckTexts,
  lookAndFixDeck,
  lookAndFixWorkbook,
  workbookTexts,
  type ReviewFinding,
} from "@vatsonai/office-compile";
import {
  bodyGaps,
  deckLayoutScan,
  detachedPieLegends,
  findOfficeTools,
  flatLineCharts,
  OFF_CENTRE_MAX_IN,
  pdfWords,
  renderToPngs,
  validatePackage,
  workbookLayoutScan,
  type OfficeTools,
} from "@vatsonai/office-render";
import { parseDeckSpec, parseDocumentSpec, parseWorkbookSpec, proseStats, type ProseStats, type StyleText } from "@vatsonai/office-spec";
import JSZip from "jszip";

import { BRIEFS, type Brief } from "./briefs.ts";
import { SEEDED } from "./seeded.ts";
import { documentTexts, wordStructure, type WordStructure } from "./word.ts";

export interface BriefScore {
  id: string;
  format: Brief["format"];
  locale: string;
  valid: boolean;
  formulas: number | null;
  formulaErrors: number | null;
  charts: number;
  expectCharts: number;
  /** Compiler findings that say a text does not fit its box. */
  overflow: number;
  /** Decks and documents: words (5+ letters) never drawn whole, so broken across lines or cut. */
  brokenWords: string[];
  /** Decks: words drawn outside their shape. */
  offBox: string[];
  /** Workbooks: text-cell words clipped at the cell edge, and numbers printed as ###. */
  clipped: string[];
  hashes: number | null;
  /** Language tags in the package that are not the brief's locale. */
  foreignLang: string[];
  flatLines: number;
  pieLegendGaps: number;
  /** Decks: stat and timeline slides whose group sits off the body's centre. */
  offCentre: string[];
  /** Documents: heading styles and Word numbering. */
  word: WordStructure | null;
  prose: ProseStats | null;
  pages: number;
  gate: "pass" | "fail";
  why: string[];
}

const CHART_PART = /^(xl\/charts|ppt\/charts|ppt\/slides\/charts)\/chart\d+\.xml$/;
const LANG_TAG = /(?<![:\w])lang="([^"]*)"|<c:lang\s+val="([^"]*)"|<w:lang\b[^>]*\bw:val="([^"]*)"/g;
/** The slide body band the deck compiler centres stat and timeline groups in (inches; same for 16:9 and 4:3). */
const BODY_BAND_IN = { top: 1.55, bottom: 6.75 };
const CENTRED_KINDS = new Set(["stat", "timeline"]);
const TITLE_PATH = /^(title|sheets\[\d+\]\.name)$|\.title$|\.heading$/;
const ITEM_PATH = /\.(bullets|items)\[\d+\]$/;

async function countCharts(zip: JSZip): Promise<number> {
  return Object.keys(zip.files).filter((p) => CHART_PART.test(p)).length;
}

/** Language tags in any XML part that differ from `expected`, as "tag xN". */
async function foreignLangTags(zip: JSZip, expected: string): Promise<string[]> {
  const counts = new Map<string, number>();
  for (const [path, file] of Object.entries(zip.files)) {
    if (file.dir || !/\.xml$/.test(path)) continue;
    const xml = await file.async("string");
    for (const m of xml.matchAll(LANG_TAG)) {
      const tag = m[1] ?? m[2] ?? m[3] ?? "";
      if (tag.toLowerCase() !== expected.toLowerCase()) counts.set(tag, (counts.get(tag) ?? 0) + 1);
    }
  }
  return [...counts].sort((a, b) => b[1] - a[1]).map(([tag, n]) => `${tag || "(empty)"} x${n}`);
}

/** Words of 5+ letters in `texts` that never appear whole among the rendered words. */
async function brokenDocumentWords(texts: readonly [string, string][], pdf: Uint8Array, tools: OfficeTools): Promise<string[]> {
  const tokens = (s: string) => s.split(/[^\p{L}\p{N}]+/u).filter(Boolean);
  const drawn = new Set((await pdfWords(pdf, tools)).flatMap((p) => p.words.flatMap((w) => tokens(w.text))));
  const missing = new Set<string>();
  for (const [, text] of texts) for (const t of tokens(text)) if (t.length >= 5 && /\p{L}/u.test(t) && !drawn.has(t)) missing.add(t);
  return [...missing];
}

function prose(texts: StyleText[], lang: string): ProseStats {
  return proseStats(texts, { lang, isTitle: (p) => TITLE_PATH.test(p), isItem: (p) => ITEM_PATH.test(p) });
}

const fits = (findings: readonly ReviewFinding[]) => findings.filter((f) => /does not fit/.test(f.message)).length;

export async function scoreBrief(brief: Brief, tools: OfficeTools, pngDir?: string): Promise<BriefScore> {
  const why: string[] = [];
  const score: BriefScore = {
    id: brief.id,
    format: brief.format,
    locale: "",
    valid: false,
    formulas: null,
    formulaErrors: null,
    charts: 0,
    expectCharts: brief.expectCharts,
    overflow: 0,
    brokenWords: [],
    offBox: [],
    clipped: [],
    hashes: null,
    foreignLang: [],
    flatLines: 0,
    pieLegendGaps: 0,
    offCentre: [],
    word: null,
    prose: null,
    pages: 0,
    gate: "fail",
    why,
  };

  let bytes: Uint8Array | null = null;
  let kind: "xlsx" | "pptx" | "docx";
  if (brief.format === "workbook") {
    kind = "xlsx";
    const parsed = parseWorkbookSpec(brief.spec);
    score.locale = parsed.ok ? parsed.spec.locale : "";
    const run = await lookAndFixWorkbook(brief.spec, { tools, recalc: "always", maxRounds: 0 });
    const r = run.result;
    score.overflow = fits(run.findings);
    if (r.ok) {
      bytes = r.bytes;
      score.valid = r.package.ok;
      score.formulas = r.formulaCount;
      score.formulaErrors = 0;
    } else if (r.stage === "formulas") {
      bytes = r.bytes;
      score.valid = true;
      score.formulaErrors = r.errors.length;
    }
    if (parsed.ok) score.prose = prose(workbookTexts(parsed.spec), parsed.spec.locale);
  } else if (brief.format === "deck") {
    kind = "pptx";
    const parsed = parseDeckSpec(brief.spec);
    score.locale = parsed.ok ? parsed.spec.lang : "";
    const run = await lookAndFixDeck(brief.spec, { tools, render: "never", maxRounds: 0 });
    score.overflow = fits(run.findings);
    if (run.result.ok) {
      bytes = run.result.bytes;
      score.valid = run.result.package.ok;
    }
    if (parsed.ok) score.prose = prose(deckTexts(parsed.spec), parsed.spec.lang);
  } else {
    kind = "docx";
    const built = await buildDocument(brief.spec);
    if (built.ok) {
      bytes = built.bytes;
      score.valid = built.package.ok;
      score.locale = built.spec.lang;
      score.word = await wordStructure(bytes, built.spec);
      score.prose = prose(documentTexts(built.spec), built.spec.lang);
    }
  }

  if (!bytes) {
    why.push("spec rejected");
    return score;
  }
  const zip = await JSZip.loadAsync(bytes);
  score.charts = await countCharts(zip);
  score.foreignLang = await foreignLangTags(zip, score.locale);
  score.flatLines = (await flatLineCharts(bytes)).length;
  score.pieLegendGaps = kind === "pptx" ? (await detachedPieLegends(bytes)).length : 0;

  try {
    const out = await renderToPngs(bytes, kind, { tools, locale: score.locale, dpi: 50 });
    score.pages = out.pages.length;
    if (pngDir && out.pages.length) {
      await mkdir(pngDir, { recursive: true });
      await Promise.all(out.pages.map((png, i) => writeFile(join(pngDir, `${brief.id}-${i + 1}.png`), png)));
    }
    if (kind === "pptx") {
      const layout = await deckLayoutScan(bytes, out.pdf, tools);
      score.brokenWords = layout.brokenWords.map((w) => `${w.slide}:${w.word}`);
      score.offBox = layout.offBox.map((w) => `${w.slide}:${w.word}`);
      const pages = await pdfWords(out.pdf, tools);
      const slides = brief.format === "deck" ? (brief.spec.slides ?? []) : [];
      slides.forEach((slide, i) => {
        const gaps = CENTRED_KINDS.has(slide.kind) && pages[i] ? bodyGaps(pages[i]!, BODY_BAND_IN.top, BODY_BAND_IN.bottom) : null;
        if (gaps && Math.abs(gaps.bottomIn - gaps.topIn) > OFF_CENTRE_MAX_IN) score.offCentre.push(`${i + 1}: ${gaps.topIn}/${gaps.bottomIn} in`);
      });
      if (score.pages !== slides.length) why.push(`${score.pages} pages for ${slides.length} slides`);
    } else if (kind === "xlsx") {
      const layout = await workbookLayoutScan(bytes, out.pdf, tools);
      score.clipped = layout.clipped.map((c) => `${c.sheet}!${c.ref}:${c.word}`);
      score.hashes = layout.hashes;
    } else if (brief.format === "document") {
      const parsed = parseDocumentSpec(brief.spec);
      if (parsed.ok) score.brokenWords = await brokenDocumentWords(documentTexts(parsed.spec), out.pdf, tools);
    }
  } catch (e) {
    why.push(`render failed: ${e instanceof Error ? e.message.split("\n")[0] : String(e)}`);
  }

  if (!score.valid) why.push("package invalid");
  if (score.formulaErrors) why.push(`${score.formulaErrors} formula errors`);
  if (score.charts < brief.expectCharts) why.push(`${score.charts}/${brief.expectCharts} native charts`);
  if (score.pages === 0) why.push("no rendered pages");
  if (score.overflow) why.push(`${score.overflow} texts do not fit`);
  if (score.brokenWords.length) why.push(`broken words: ${score.brokenWords.slice(0, 4).join(", ")}`);
  if (score.offBox.length) why.push(`text outside its box: ${score.offBox.slice(0, 4).join(", ")}`);
  if (score.clipped.length) why.push(`clipped: ${score.clipped.slice(0, 4).join(", ")}`);
  if (score.hashes) why.push(`${score.hashes} cells print as ###`);
  if (score.foreignLang.length) why.push(`language tags not ${score.locale}: ${score.foreignLang.slice(0, 3).join(", ")}`);
  if (score.flatLines) why.push(`${score.flatLines} flat line charts`);
  if (score.pieLegendGaps) why.push(`${score.pieLegendGaps} pie legends far from the pie`);
  if (score.offCentre.length) why.push(`off-centre groups: ${score.offCentre.join(", ")}`);
  const w = score.word;
  if (w) {
    if (w.styledHeadings < w.headings) why.push(`${w.styledHeadings}/${w.headings} headings use a heading style`);
    if (w.numbered.number < w.listItems.number) why.push(`${w.numbered.number}/${w.listItems.number} numbered items use Word numbering`);
    if (w.numbered.bullet < w.listItems.bullet) why.push(`${w.numbered.bullet}/${w.listItems.bullet} bullets use Word numbering`);
    if (w.typedMarkers) why.push(`${w.typedMarkers} paragraphs start with a typed list marker`);
  }
  score.gate = why.length === 0 ? "pass" : "fail";
  return score;
}

const n0 = (xs: readonly unknown[]) => String(xs.length);

export function scorecardMarkdown(rows: readonly BriefScore[]): string {
  const head = [
    "| Brief | Format | Locale | Valid file | Formulas (errors) | Native charts | Text that does not fit | Broken words / off box | Clipped / ### | Language tags | Flat lines / pie gaps / off-centre | Headings / numbering | Weak prose per 1,000 words | Pages | Gate |",
    "|---|---|---|---|---|---|---|---|---|---|---|---|---|---|---|",
  ];
  const body = rows.map((r) => {
    const w = r.word;
    const cells = [
      r.id,
      r.format,
      r.locale,
      r.valid ? "yes" : "no",
      r.formulas === null && r.formulaErrors === null ? "-" : `${r.formulas ?? "-"} (${r.formulaErrors ?? "-"})`,
      `${r.charts}/${r.expectCharts}`,
      String(r.overflow),
      r.format === "workbook" ? "-" : `${n0(r.brokenWords)} / ${r.format === "deck" ? n0(r.offBox) : "-"}`,
      r.format === "workbook" ? `${n0(r.clipped)} / ${r.hashes ?? "-"}` : "-",
      r.foreignLang.length ? r.foreignLang.join(", ") : "all match",
      `${r.flatLines} / ${r.format === "deck" ? r.pieLegendGaps : "-"} / ${r.format === "deck" ? n0(r.offCentre) : "-"}`,
      w ? `${w.styledHeadings}/${w.headings} / ${w.numbered.number + w.numbered.bullet}/${w.listItems.number + w.listItems.bullet}` : "-",
      r.prose ? `${r.prose.per1000} (${r.prose.words} words)` : "-",
      String(r.pages),
      r.gate === "pass" ? "pass" : `FAIL: ${r.why.join("; ")}`,
    ];
    return `| ${cells.join(" | ")} |`;
  });
  return [...head, ...body].join("\n");
}

async function main() {
  const args = process.argv.slice(2);
  const flag = (name: string) => {
    const i = args.indexOf(name);
    return i >= 0 ? args[i + 1] : undefined;
  };
  const tools = findOfficeTools();
  if (!tools) {
    console.error("scorecard: LibreOffice (soffice) and Poppler (pdftoppm, pdftotext) are needed; set OFFICE_SOFFICE_PATH / OFFICE_PDFTOPPM_PATH if they are installed elsewhere.");
    process.exit(2);
  }
  const only = flag("--only")?.split(",");
  const set = args.includes("--seeded") ? SEEDED : BRIEFS;
  const rows: BriefScore[] = [];
  for (const brief of set.filter((b) => !only || only.includes(b.id))) rows.push(await scoreBrief(brief, tools, flag("--pngs")));
  const table = scorecardMarkdown(rows);
  console.log(table);
  const out = flag("--out");
  if (out) await writeFile(out, `${table}\n`);
  const passed = rows.filter((r) => r.gate === "pass").length;
  console.log(`\n${passed}/${rows.length} briefs pass every gate.`);
  process.exitCode = passed === rows.length ? 0 : 1;
}

await main();

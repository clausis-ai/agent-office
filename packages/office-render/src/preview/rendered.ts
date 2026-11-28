import { bodyGaps, deckTextBoxes, DECK_BODY_BAND_IN, OFF_CENTRE_MAX_IN, parseBboxHtml, RULE_MIN_CLEARANCE_PT, ruleClearance, scanDeckLayout, type PdfPage } from "../deck-layout";
import { emptyAreaRatio, NEAR_EMPTY_RATIO } from "../page-fill";
import { normalizeLocale, profileXcu } from "../tools";
import { scanWorkbookLayout, workbookTextCells } from "../workbook-layout";
import { hasFrame, type DeckModel } from "./deck";
import type { PreviewFinding, PreviewImage, PreviewKind, PreviewRunner } from "./types";

// Level 2: LibreOffice renders the file to PDF where the runner runs commands
// (inside the eve sandbox, next to the file), Poppler places every word, and
// the office-render measures run on the real render. PNGs of the pages come
// from the same PDF. Nothing reaches the network; the temp folder is removed.

const q = (s: string) => `'${s.replace(/'/g, `'\\''`)}'`;

/** Finds soffice, pdftoppm and pdftotext in the runner and makes a temp folder; null when one is missing. */
async function locate(runner: PreviewRunner, signal: AbortSignal): Promise<{ soffice: string; pdftoppm: string; pdftotext: string; dir: string } | string> {
  const script = [
    'S="${OFFICE_SOFFICE:-}"',
    '[ -n "$S" ] && [ -x "$S" ] || S="$(command -v soffice || command -v libreoffice || true)"',
    'for c in /usr/lib/libreoffice/program/soffice /opt/libreoffice/program/soffice /opt/homebrew/bin/soffice /Applications/LibreOffice.app/Contents/MacOS/soffice; do [ -n "$S" ] || { [ -x "$c" ] && S="$c"; }; done',
    'P="$(command -v pdftoppm || true)"; T="$(command -v pdftotext || true)"',
    'if [ -n "$S" ] && [ -n "$P" ] && [ -n "$T" ]; then D="$(mktemp -d "${TMPDIR:-/tmp}/office-preview-XXXXXX")"; fi',
    'printf "%s|%s|%s|%s" "$S" "$P" "$T" "${D:-}"',
  ].join("\n");
  const r = await runner.run({ command: script, signal });
  const [soffice, pdftoppm, pdftotext, dir] = r.stdout.trim().split("|");
  if (r.exitCode !== 0) return "the sandbox could not run the LibreOffice check";
  if (!soffice) return "LibreOffice (soffice) is not installed where the file is";
  if (!pdftoppm || !pdftotext) return "Poppler (pdftoppm, pdftotext) is not installed where the file is";
  if (!dir) return "no temp folder";
  return { soffice, pdftoppm, pdftotext, dir };
}

/** `timeout` when the runner has it (Linux), so a stuck LibreOffice is killed there too. */
const limited = (seconds: number, cmd: string) => `if command -v timeout >/dev/null 2>&1; then timeout -s KILL ${seconds} ${cmd}; else ${cmd}; fi`;

export interface RenderedFile {
  pages: PdfPage[];
  images: PreviewImage[];
  ms: number;
}

/**
 * Renders the file with LibreOffice where `runner` runs commands. `path` is
 * the file's path there (it is copied, never changed); without one the bytes
 * are written to the temp folder. Returns a reason string when level 2
 * cannot run.
 */
export async function renderInRunner(
  bytes: Uint8Array,
  kind: PreviewKind,
  runner: PreviewRunner,
  opts: { path?: string; locale?: string; timeoutMs: number; imagePages: number[]; imageWidth: number; maxImageBytes: number },
): Promise<RenderedFile | string> {
  const t0 = Date.now();
  const ac = new AbortController();
  const timer = setTimeout(() => ac.abort(), opts.timeoutMs + 30_000);
  let dir: string | undefined;
  try {
    const found = await locate(runner, ac.signal);
    if (typeof found === "string") return found;
    dir = found.dir;
    const input = `${dir}/file.${kind}`;
    if (opts.path) {
      const cp = await runner.run({ command: `cp ${q(opts.path)} ${q(input)}`, signal: ac.signal });
      if (cp.exitCode !== 0) return `could not copy ${opts.path}`;
    } else await runner.writeBinaryFile({ path: input, content: bytes });
    await runner.writeBinaryFile({ path: `${dir}/profile/user/registrymodifications.xcu`, content: new TextEncoder().encode(profileXcu(normalizeLocale(opts.locale))) });
    const seconds = Math.ceil(opts.timeoutMs / 1000);
    const convert = limited(seconds, `${q(found.soffice)} ${q(`-env:UserInstallation=file://${dir}/profile`)} --headless --norestore --nolockcheck --convert-to pdf --outdir ${q(dir)} ${q(input)}`);
    const r = await runner.run({ command: `${convert} >/dev/null 2>&1; test -s ${q(`${dir}/file.pdf`)}`, signal: ac.signal });
    if (r.exitCode !== 0) return "LibreOffice did not produce a PDF (timeout or crash)";
    const words = await runner.run({ command: limited(seconds, `${q(found.pdftotext)} -bbox -enc UTF-8 ${q(`${dir}/file.pdf`)} -`), signal: ac.signal });
    if (words.exitCode !== 0) return "pdftotext failed";
    const pages = parseBboxHtml(words.stdout);
    const images: PreviewImage[] = [];
    const wanted = opts.imagePages.filter((p) => p >= 1 && p <= pages.length);
    for (let width = opts.imageWidth; wanted.length && width >= 300; width = Math.round(width * 0.7)) {
      images.length = 0;
      for (const page of wanted) {
        const prefix = `${dir}/img-${width}-${page}`;
        const ppm = await runner.run({ command: limited(seconds, `${q(found.pdftoppm)} -png -f ${page} -l ${page} -scale-to-x ${width} -scale-to-y -1 -singlefile ${q(`${dir}/file.pdf`)} ${q(prefix)}`), signal: ac.signal });
        const png = ppm.exitCode === 0 ? await runner.readBinaryFile({ path: `${prefix}.png` }) : null;
        if (png) images.push({ page, png, width, height: pngHeight(png) });
      }
      if (images.reduce((a, i) => a + i.png.length, 0) <= opts.maxImageBytes) break;
    }
    while (images.reduce((a, i) => a + i.png.length, 0) > opts.maxImageBytes) images.pop();
    return { pages, images, ms: Date.now() - t0 };
  } finally {
    clearTimeout(timer);
    if (dir) await Promise.resolve(runner.run({ command: `rm -rf ${q(dir)}` })).catch(() => undefined);
  }
}

/** Height from a PNG's IHDR chunk. */
export function pngHeight(png: Uint8Array): number {
  return png.length >= 24 ? ((png[20]! << 24) | (png[21]! << 16) | (png[22]! << 8) | png[23]!) >>> 0 : 0;
}

/** Ids of level 1 estimates that a level 2 measurement replaces, per format. */
export const MEASURED_IDS: Record<PreviewKind, string[]> = {
  pptx: ["text-overflow", "word-break", "off-centre", "rule-clearance"],
  xlsx: ["cell-clipped"],
  docx: ["lonely-last-page", "near-empty"],
};

/** Level 2 findings from the render. */
export async function renderedFindings(kind: PreviewKind, bytes: Uint8Array, pages: PdfPage[], deck?: DeckModel): Promise<PreviewFinding[]> {
  const out: PreviewFinding[] = [];
  const add = (id: string, severity: PreviewFinding["severity"], location: string, message: string, fix: string) => out.push({ id, severity, location, message, fix, level: 2 });
  if (kind === "pptx") {
    const boxes = await deckTextBoxes(bytes);
    // Axis labels and ticks are drawn inside the chart frame; their figures are no other box's overflow.
    const inChart = (i: number, w: PdfPage["words"][number]) =>
      (boxes[i] ?? []).some((b) => b.chart && (w.x0 + w.x1) / 2 >= b.x0 && (w.x0 + w.x1) / 2 <= b.x1 && (w.y0 + w.y1) / 2 >= b.y0 && (w.y0 + w.y1) / 2 <= b.y1);
    const scan = scanDeckLayout(boxes, pages.map((p, i) => ({ ...p, words: p.words.filter((w) => !inChart(i, w)) })));
    const spec = (n: number) => `slides[${n - 1}]`;
    const off = new Map<number, { word: string; byPt: number }[]>();
    for (const o of scan.offBox) off.set(o.slide, [...(off.get(o.slide) ?? []), o]);
    for (const [slide, list] of off) {
      const worst = list.reduce((a, b) => (b.byPt > a.byPt ? b : a));
      add("text-overflow", "error", `slide ${slide}`, `In the render, ${list.length} word${list.length === 1 ? "" : "s"} ("${worst.word}"...) sit outside their box, up to ${worst.byPt} pt.`, `Cut words in ${spec(slide)} or split it into two slides.`);
    }
    for (const b of scan.brokenWords) add("word-break", "warning", `slide ${b.slide}`, `In the render, "${b.word}" breaks across lines or is cut.`, `Use fewer or shorter words in ${spec(b.slide)}.`);
    deck?.slides.forEach((slide, i) => {
      const page = pages[i];
      if (!page || !slide.shapes.some((s) => s.ph === "title" && !s.inherited && s.y + s.h < deck.heightPt * 0.3)) return;
      const scale = deck.heightPt / 540;
      const gaps = bodyGaps(page, DECK_BODY_BAND_IN.top * scale, DECK_BODY_BAND_IN.bottom * scale);
      const band = (DECK_BODY_BAND_IN.bottom - DECK_BODY_BAND_IN.top) * scale;
      if (gaps && !hasFrame(slide, deck) && band - gaps.topIn - gaps.bottomIn < band * 0.65 && Math.abs(gaps.bottomIn - gaps.topIn) > OFF_CENTRE_MAX_IN) {
        add("off-centre", "warning", `slide ${slide.n}`, `In the render, the content sits ${gaps.topIn < gaps.bottomIn ? "high" : "low"}: ${gaps.topIn} in above it, ${gaps.bottomIn} in below.`, `Add content to ${spec(slide.n)} or choose a slide kind that fills the space.`);
      }
      const title = slide.shapes.find((s) => s.ph === "title" && !s.inherited)!;
      const rule = slide.shapes.find((s) => s.kind === "shape" && s.h <= 6 && s.w <= 200 && s.fill && s.y >= title.y + title.h - 4 && s.y <= title.y + title.h + 30);
      const clearance = rule ? ruleClearance(page, { x0: rule.x, x1: rule.x + rule.w, y0: rule.y }) : null;
      if (clearance !== null && clearance < RULE_MIN_CLEARANCE_PT) add("rule-clearance", "warning", `slide ${slide.n}`, `In the render, the accent rule sits ${clearance} pt under the title letters.`, `Shorten the title of ${spec(slide.n)}.`);
    });
  } else if (kind === "xlsx") {
    const scan = scanWorkbookLayout(await workbookTextCells(bytes), pages);
    const by = new Map<string, string[]>();
    for (const c of scan.clipped) by.set(`sheet "${c.sheet}"!${c.ref}`, [...(by.get(`sheet "${c.sheet}"!${c.ref}`) ?? []), c.word]);
    for (const [location, words] of by) add("cell-clipped", "error", location, `In the printed sheet, ${words.length} word${words.length === 1 ? "" : "s"} of the cell are cut off ("${words[0]}").`, "Set a wider column in the spec, wrap the cell, or shorten the text.");
    if (scan.hashes > 0) add("number-hash", "warning", "file", `The printed sheets show ${scan.hashes} cell${scan.hashes === 1 ? "" : "s"} as ### (a number wider than its column).`, "Set wider columns for the number columns in the spec.");
  } else {
    const last = pages.length - 1;
    if (pages.length > 1 && emptyAreaRatio(pages[last]!) >= 0.85) add("lonely-last-page", "warning", `page ${last + 1}`, `In the render, the last page is ${Math.round(emptyAreaRatio(pages[last]!) * 100)}% empty.`, "Cut a few lines, or remove a page break, so the text ends on the page before.");
    pages.slice(0, last).forEach((page, i) => {
      if (emptyAreaRatio(page) >= NEAR_EMPTY_RATIO) add("near-empty", "warning", `page ${i + 1}`, `In the render, page ${i + 1} is almost empty.`, "Remove the page break block before this point, or move content up.");
    });
  }
  return out;
}

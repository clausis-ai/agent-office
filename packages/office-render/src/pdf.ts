import { PDFDocument } from "pdf-lib";
import { parseDeck } from "./preview/deck";
import { loadRasteriser, slideSvg } from "./preview/draw";
import { hostRunner, parsePages, sniffKind } from "./preview/preview";
import type { PreviewKind, PreviewRunner } from "./preview/types";
import { normalizeLocale, profileXcu } from "./tools";

// PDF export. LibreOffice converts the file where a runner runs commands (an
// eve sandbox, or this machine through `hostRunner()`), with PDF/A and a page
// range as export filter options. Without LibreOffice a deck is drawn with
// the level 1.5 slide renderer (resvg) and the slide images are written into
// a multi-page PDF; a document or workbook cannot be exported then.

export interface ExportPdfOptions {
  /** Default: from the bytes. */
  kind?: PreviewKind;
  /** Pages or slides to export, e.g. "1-3,5". Default: all. */
  pages?: string;
  /** PDF/A-2b, for archiving. Only LibreOffice writes it. Default false. */
  pdfA?: boolean;
  /** Runs LibreOffice (an eve sandbox handle fits). Tried first. */
  runner?: PreviewRunner;
  /** The file's path inside the runner, when it is already there. */
  path?: string;
  /** Also try LibreOffice on this machine when the runner has none. Default true. */
  host?: boolean;
  /** Draw decks when no LibreOffice is found. Default true. */
  draw?: boolean;
  /** Resolution of drawn slides, in dots per inch. Default 150. */
  dpi?: number;
  /** Locale for number and date formats in LibreOffice. Default en-US. */
  locale?: string;
  /** Per external command. Default 120 s. */
  timeoutMs?: number;
}

export interface ExportPdfResult {
  pdf: Uint8Array;
  /** Pages in the PDF. */
  pages: number;
  /** `libreoffice`: a real render; `drawn`: slide images from the level 1.5 renderer. */
  engine: "libreoffice" | "drawn";
  /** Where LibreOffice ran. */
  where?: "runner" | "host";
  pdfA: boolean;
  /** Things the reader of the result should know (no PDF/A, text is not selectable). */
  notes: string[];
  ms: number;
  msPerPage: number;
}

/** No LibreOffice anywhere, and the file is not a deck that can be drawn. */
export class PdfExportUnavailableError extends Error {
  constructor(message: string) {
    super(message);
    this.name = "PdfExportUnavailableError";
  }
}

const q = (s: string) => `'${s.replace(/'/g, `'\\''`)}'`;
const FILTER: Record<PreviewKind, string> = { pptx: "impress_pdf_Export", xlsx: "calc_pdf_Export", docx: "writer_pdf_Export" };

/** "1-3, 5" as LibreOffice's PageRange ("1-3;5"); null when it names no page. */
export function pageRangeFilter(pages: string | undefined): string | null {
  const parts: string[] = [];
  for (const part of (pages ?? "").split(",")) {
    const m = /^\s*(\d+)\s*(?:-\s*(\d+))?\s*$/.exec(part);
    if (!m) continue;
    const a = Number(m[1]);
    const b = m[2] ? Number(m[2]) : a;
    if (Math.min(a, b) < 1) continue;
    parts.push(a === b ? String(a) : `${Math.min(a, b)}-${Math.max(a, b)}`);
  }
  return parts.length ? parts.join(";") : null;
}

/** The `--convert-to` argument: PDF with the kind's export filter and its options as JSON. */
export function pdfConvertArg(kind: PreviewKind, opts: { pdfA?: boolean; pages?: string }): string {
  const o: Record<string, { type: string; value: string }> = {};
  if (opts.pdfA) o.SelectPdfVersion = { type: "long", value: "2" };
  const range = pageRangeFilter(opts.pages);
  if (range) o.PageRange = { type: "string", value: range };
  return Object.keys(o).length ? `pdf:${FILTER[kind]}:${JSON.stringify(o)}` : `pdf:${FILTER[kind]}`;
}

const limited = (seconds: number, cmd: string) => `if command -v timeout >/dev/null 2>&1; then timeout -s KILL ${seconds} ${cmd}; else ${cmd}; fi`;

/** LibreOffice to PDF where the runner runs commands; a reason string when it cannot. */
async function libreOfficePdf(bytes: Uint8Array, kind: PreviewKind, runner: PreviewRunner, opts: ExportPdfOptions & { path?: string }): Promise<Uint8Array | string> {
  const timeoutMs = opts.timeoutMs ?? 120_000;
  const ac = new AbortController();
  const timer = setTimeout(() => ac.abort(), timeoutMs + 30_000);
  let dir: string | undefined;
  try {
    const script = [
      'S="${OFFICE_SOFFICE:-}"',
      '[ -n "$S" ] && [ -x "$S" ] || S="$(command -v soffice || command -v libreoffice || true)"',
      'for c in /usr/lib/libreoffice/program/soffice /opt/libreoffice/program/soffice /opt/homebrew/bin/soffice /Applications/LibreOffice.app/Contents/MacOS/soffice; do [ -n "$S" ] || { [ -x "$c" ] && S="$c"; }; done',
      'if [ -n "$S" ]; then D="$(mktemp -d "${TMPDIR:-/tmp}/office-pdf-XXXXXX")"; fi',
      'printf "%s|%s" "$S" "${D:-}"',
    ].join("\n");
    const found = await runner.run({ command: script, signal: ac.signal });
    const [soffice, tmp] = found.stdout.trim().split("|");
    if (found.exitCode !== 0 || !soffice) return "LibreOffice (soffice) is not installed";
    if (!tmp) return "no temp folder";
    dir = tmp;
    const input = `${dir}/file.${kind}`;
    if (opts.path) {
      const cp = await runner.run({ command: `cp ${q(opts.path)} ${q(input)}`, signal: ac.signal });
      if (cp.exitCode !== 0) return `could not copy ${opts.path}`;
    } else await runner.writeBinaryFile({ path: input, content: bytes });
    await runner.writeBinaryFile({ path: `${dir}/profile/user/registrymodifications.xcu`, content: new TextEncoder().encode(profileXcu(normalizeLocale(opts.locale))) });
    const convert = limited(
      Math.ceil(timeoutMs / 1000),
      `${q(soffice)} ${q(`-env:UserInstallation=file://${dir}/profile`)} --headless --norestore --nolockcheck --convert-to ${q(pdfConvertArg(kind, opts))} --outdir ${q(dir)} ${q(input)}`,
    );
    const r = await runner.run({ command: `${convert} >/dev/null 2>&1; test -s ${q(`${dir}/file.pdf`)}`, signal: ac.signal });
    if (r.exitCode !== 0) return "LibreOffice did not produce a PDF (timeout, crash, or a page range outside the file)";
    return (await runner.readBinaryFile({ path: `${dir}/file.pdf` })) ?? "the PDF could not be read back";
  } catch (e) {
    return `LibreOffice failed (${e instanceof Error ? e.message.split("\n")[0] : String(e)})`;
  } finally {
    clearTimeout(timer);
    if (dir) await Promise.resolve(runner.run({ command: `rm -rf ${q(dir)}` })).catch(() => undefined);
  }
}

/** Title from the package's core properties, for the drawn PDF's metadata. */
async function coreTitle(bytes: Uint8Array): Promise<string | undefined> {
  const JSZip = (await import("jszip")).default;
  const core = await (await JSZip.loadAsync(bytes)).file("docProps/core.xml")?.async("string");
  const t = core ? /<dc:title>([^<]*)<\/dc:title>/.exec(core)?.[1] : undefined;
  return t?.replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&amp;/g, "&");
}

/** Slides drawn by the level 1.5 renderer, one image per PDF page at the slide's own size. */
async function drawnDeckPdf(bytes: Uint8Array, opts: ExportPdfOptions): Promise<{ pdf: Uint8Array; pages: number; msPerPage: number }> {
  const deck = await parseDeck(bytes);
  const shown = deck.slides.filter((s) => !s.hidden);
  let wanted = shown;
  if (opts.pages?.trim()) {
    const numbers = new Set(parsePages(opts.pages, deck.slides.length, 9_999));
    wanted = shown.filter((s) => numbers.has(s.n));
    if (!pageRangeFilter(opts.pages) || !wanted.length) throw new Error(`The page range "${opts.pages}" names no slide of this deck (it has ${deck.slides.length}).`);
  }
  const r = await loadRasteriser();
  const width = Math.round((deck.widthPt / 72) * (opts.dpi ?? 150));
  const doc = await PDFDocument.create({ updateMetadata: false });
  const title = await coreTitle(bytes);
  if (title) doc.setTitle(title, { showInWindowTitleBar: true });
  doc.setProducer("");
  doc.setCreator("");
  const t0 = Date.now();
  for (const slide of wanted) {
    const png = await doc.embedPng(r.render(slideSvg(deck, slide), width));
    doc.addPage([deck.widthPt, deck.heightPt]).drawImage(png, { x: 0, y: 0, width: deck.widthPt, height: deck.heightPt });
  }
  const msPerPage = wanted.length ? Math.round((Date.now() - t0) / wanted.length) : 0;
  return { pdf: await doc.save(), pages: wanted.length, msPerPage };
}

async function pageCount(pdf: Uint8Array): Promise<number> {
  return (await PDFDocument.load(pdf, { updateMetadata: false, ignoreEncryption: true })).getPageCount();
}

/**
 * Exports a .pptx, .xlsx or .docx to PDF. Tries LibreOffice in `runner`, then
 * on this machine; draws a deck when neither has it. Throws
 * `PdfExportUnavailableError` for a document or workbook without LibreOffice.
 */
export async function exportPdf(bytes: Uint8Array, opts: ExportPdfOptions = {}): Promise<ExportPdfResult> {
  const t0 = Date.now();
  const kind = opts.kind ?? sniffKind(bytes);
  if (!kind) throw new Error("Not a .pptx, .xlsx or .docx file.");
  const reasons: string[] = [];
  const tries: { runner: PreviewRunner; where: "runner" | "host"; path?: string }[] = [];
  if (opts.runner) tries.push({ runner: opts.runner, where: "runner", path: opts.path });
  if (opts.host !== false) tries.push({ runner: hostRunner(), where: "host" });
  for (const t of tries) {
    const out = await libreOfficePdf(bytes, kind, t.runner, { ...opts, path: t.path });
    if (typeof out === "string") {
      reasons.push(`${t.where === "runner" ? "sandbox" : "this machine"}: ${out}`);
      continue;
    }
    const pages = await pageCount(out);
    const ms = Date.now() - t0;
    return { pdf: out, pages, engine: "libreoffice", where: t.where, pdfA: Boolean(opts.pdfA), notes: [], ms, msPerPage: pages ? Math.round(ms / pages) : 0 };
  }
  if (kind === "pptx" && opts.draw !== false) {
    const drawn = await drawnDeckPdf(bytes, opts);
    const notes = ["No LibreOffice: slides were drawn as images by the built-in renderer, so text in the PDF is not selectable and fonts are approximate."];
    if (opts.pdfA) notes.push("Not PDF/A: only LibreOffice writes PDF/A.");
    return { ...drawn, engine: "drawn", pdfA: false, notes, ms: Date.now() - t0 };
  }
  const what = kind === "docx" ? "A Word document" : kind === "xlsx" ? "An Excel workbook" : "This deck";
  throw new PdfExportUnavailableError(
    `${what} needs LibreOffice to become a PDF, and none was found (${reasons.join("; ") || "LibreOffice lookup was turned off"}). Install it where the file is (installOfficePreview) or give the person the ${kind} file.`,
  );
}

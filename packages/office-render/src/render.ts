import { readdir, readFile, writeFile } from "node:fs/promises";
import { join } from "node:path";
import { scanWorkbook, type WorkbookScan } from "./formula-errors";
import { normalizeLocale, requireOfficeTools, run, scratch, soffice, type OfficeTools } from "./tools";
import type { OfficeKind } from "./validate";

export interface RenderOptions {
  /** Locale for number/date formats, e.g. "hu" or "hu-HU". Default en-US. */
  locale?: string;
  /** PNG resolution. 50 is a contact-sheet thumbnail, 110 is readable for a vision check. Default 80. */
  dpi?: number;
  /** Per external call. Default 120 s. */
  timeoutMs?: number;
  tools?: OfficeTools;
}

export interface RenderResult {
  pdf: Uint8Array;
  /** One PNG per page (docx/xlsx) or slide (pptx), in order. */
  pages: Uint8Array[];
  ms: number;
}

const pageNo = (name: string) => Number(/-(\d+)\.png$/.exec(name)?.[1] ?? 0);

/** Office file -> PDF (LibreOffice, recalculating formulas) -> one PNG per page (pdftoppm). */
export async function renderToPngs(bytes: Uint8Array, kind: OfficeKind, opts: RenderOptions = {}): Promise<RenderResult> {
  const t0 = Date.now();
  const tools = opts.tools ?? requireOfficeTools();
  const timeout = opts.timeoutMs ?? 120_000;
  const dir = await scratch(normalizeLocale(opts.locale));
  try {
    const input = join(dir.inDir, `file.${kind}`);
    await writeFile(input, bytes);
    await soffice(tools, dir.profileUrl, "pdf", input, dir.outDir, timeout);
    const pdfPath = join(dir.outDir, "file.pdf");
    const pdf = new Uint8Array(await readFile(pdfPath));
    await run(tools.pdftoppm, ["-png", "-r", String(opts.dpi ?? 80), pdfPath, join(dir.outDir, "page")], timeout);
    const names = (await readdir(dir.outDir)).filter((n) => n.startsWith("page-") && n.endsWith(".png"));
    names.sort((a, b) => pageNo(a) - pageNo(b));
    const pages = await Promise.all(names.map(async (n) => new Uint8Array(await readFile(join(dir.outDir, n)))));
    return { pdf, pages, ms: Date.now() - t0 };
  } finally {
    await dir.dispose();
  }
}

export interface RecalcResult extends WorkbookScan {
  /** The workbook as re-saved by LibreOffice, with fresh cached values in every formula cell. */
  bytes: Uint8Array;
  ms: number;
}

/**
 * Recalculates every formula (forced: cached values in the input are ignored) and returns the
 * re-saved workbook plus the error scan of the recalculated values. Note the re-save is
 * LibreOffice's serialization; callers that want to keep their own package should only take
 * the scan, or copy the cached values back.
 */
export async function recalcWorkbook(bytes: Uint8Array, opts: Omit<RenderOptions, "dpi"> = {}): Promise<RecalcResult> {
  const t0 = Date.now();
  const tools = opts.tools ?? requireOfficeTools();
  const dir = await scratch(normalizeLocale(opts.locale));
  try {
    const input = join(dir.inDir, "file.xlsx");
    await writeFile(input, bytes);
    await soffice(tools, dir.profileUrl, "xlsx:Calc MS Excel 2007 XML", input, dir.outDir, opts.timeoutMs ?? 120_000);
    const out = new Uint8Array(await readFile(join(dir.outDir, "file.xlsx")));
    return { bytes: out, ...(await scanWorkbook(out)), ms: Date.now() - t0 };
  } finally {
    await dir.dispose();
  }
}

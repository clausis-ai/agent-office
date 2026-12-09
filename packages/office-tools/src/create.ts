// The four create tools: input in, a saved file and the text the model needs
// out. The host decides where input files come from and where the file goes.

import { createRequire } from "node:module";
import { dirname } from "node:path";

import { plural, safeFilename, withLocale } from "./files";
import { mergeFindings } from "./findings";
import { saveFile, type ToolHost } from "./host";
import { DOCUMENT_IMAGE_TYPES, hostImages, loadTableRows } from "./inputs";
import { type CreateOutput, placeholdersIn, todayLine, withoutBracketFindings } from "./result";
import type { CreateDeckInput, CreateDocumentInput, CreateWorkbookInput, WriteCsvInput } from "./schemas";
import { deckPieces, documentPieces, loadTemplate, templateLine, workbookPieces, writingFindings } from "./style";

/** Provenance written into made files: off by default (see office-compile `finishMetadata`). */
export type ProvenanceOption = boolean | { generator?: string };

export interface CreateOptions {
  /** BCP 47 tag used when a spec names none. Default "en-US". */
  locale?: string;
  /** "auto" fills formula results (LibreOffice, else IronCalc); "never" leaves them for Excel. Default "auto". */
  recalc?: "auto" | "never";
  /** Machine-readable provenance in the custom document properties. Default off. */
  provenance?: ProvenanceOption;
  /** Folder to resolve `@ironcalc/nodejs` from. Default: from this package. */
  evaluateResolveFrom?: string;
}

const DEFAULT_LOCALE = "en-US";

let ironcalcDir: string | undefined | null = null;

/** Where `@ironcalc/nodejs` is installed next to this package, or undefined. */
export function ironcalcResolveFrom(): string | undefined {
  if (ironcalcDir !== null) return ironcalcDir;
  try {
    ironcalcDir = dirname(createRequire(import.meta.url).resolve("@ironcalc/nodejs"));
  } catch {
    ironcalcDir = undefined;
  }
  return ironcalcDir;
}

/** Characters of computed values the model sees: enough to check every sheet's totals, not a data dump. */
const VALUES_MAX_CHARS = 4000;

/** Cells in a row before it is shown as its first and last columns. */
const WIDE_ROW = 14;

/** Rows a model checks first: the ones that sum, close or summarise. */
const KEY_ROW = /\b(total|net|closing|opening|ending|balance|profit|loss|margin|ebitda|cash|summary|subtotal|result|revenue|mrr|arr|payment|interest|principal)\b/i;

/** A stored number as a reader sees it: at most two decimals from 1 up, four significant digits below. */
export function readableNumber(token: string): string {
  if (!/^-?\d+\.\d{3,}$/.test(token)) return token;
  const n = Number(token);
  if (!Number.isFinite(n)) return token;
  return String(Math.abs(n) >= 1 ? Math.round(n * 100) / 100 : Number(n.toPrecision(4)));
}

/**
 * Computed values as the model checks them: every sheet gets a share of the
 * budget, and when a sheet does not fit, its first rows (title, header) and
 * its total, closing and summary rows are kept and the rest is counted.
 */
export function compactValues(text: string, maxChars = VALUES_MAX_CHARS): string {
  const sheets = text.split(/(?=^\[Sheet: )/m).filter((s) => s.trim());
  if (!sheets.length) return text;
  // Small sheets keep all their rows; what they leave goes to the larger ones.
  const sizes = sheets.map((sheet) => sheet.length);
  let budget = maxChars;
  let large = sheets.length;
  for (const size of [...sizes].sort((a, b) => a - b)) {
    if (size > budget / large) break;
    budget -= size;
    large--;
  }
  const share = large ? Math.floor(budget / large) : maxChars;
  return sheets
    .map((sheet) => {
      const lines = sheet.replace(/\n+$/, "").split("\n").map((line) => {
        const cells = line.split(" | ").map(readableNumber);
        // A long time series: the first columns and the last ones, enough to check the trend and the end.
        if (cells.length > WIDE_ROW) return [...cells.slice(0, 7), `... ${cells.length - 10} more ...`, ...cells.slice(-3)].join(" | ");
        return cells.join(" | ");
      });
      const all = lines.join("\n");
      if (all.length <= share) return all;
      const keep = new Set<number>();
      const head = Math.min(lines.length, 4);
      for (let i = 0; i < head; i++) keep.add(i);
      lines.forEach((line, i) => {
        if (KEY_ROW.test(line.split(" | ")[0] ?? "")) keep.add(i);
      });
      keep.add(lines.length - 1);
      const out: string[] = [];
      let used = 0;
      let skipped = 0;
      lines.forEach((line, i) => {
        if (keep.has(i) && used + line.length + 1 <= share) {
          if (skipped) out.push(`... (${skipped} ${skipped === 1 ? "row" : "rows"} not shown)`);
          skipped = 0;
          out.push(line);
          used += line.length + 1;
        } else {
          skipped++;
        }
      });
      if (skipped) out.push(`... (${skipped} ${skipped === 1 ? "row" : "rows"} not shown)`);
      return out.join("\n");
    })
    .join("\n");
}

/** The workbook as text with its computed results; a formula that reads the wrong row shows as a wrong number. */
async function computedValues(bytes: Uint8Array): Promise<string | undefined> {
  const { readText } = await import("@vatsonai/office-read");
  try {
    return compactValues((await readText(bytes, { kind: "xlsx", maxChars: 200_000 })).text);
  } catch {
    return undefined;
  }
}

/** A formula whose outer function returns several values, which Excel spills into the cells next to it. */
const SPILLING = /^\s*(?:=\s*)?(?:_xlfn\.(?:_xlws\.)?)?(?:SORT|SORTBY|FILTER|UNIQUE|SEQUENCE|TRANSPOSE|RANDARRAY|TOCOL|TOROW|VSTACK|HSTACK|WRAPROWS|WRAPCOLS|TAKE|DROP|CHOOSECOLS|CHOOSEROWS|EXPAND|TEXTSPLIT|MAKEARRAY)\s*\(/i;

/** Cells (`'Sheet'!G2`) whose formula spills. */
export function spillCells(spec: { sheets: readonly { name: string; cells: readonly { ref: string; formula?: string }[] }[] }): string[] {
  return spec.sheets.flatMap((sheet) => sheet.cells.filter((c) => c.formula && SPILLING.test(c.formula)).map((c) => `${/^[A-Za-z_][A-Za-z0-9_]*$/.test(sheet.name) ? sheet.name : `'${sheet.name.replace(/'/g, "''")}'`}!${c.ref}`));
}

/** create_workbook */
export async function runCreateWorkbook({ filename, template, spec }: CreateWorkbookInput, host: ToolHost, options: CreateOptions = {}): Promise<CreateOutput> {
  const locale = options.locale ?? DEFAULT_LOCALE;
  const recalc = options.recalc ?? "auto";
  const loadError = await loadTableRows(spec, host);
  if (loadError) return { ok: false, summary: loadError, today: todayLine(spec, spec.locale ?? locale), findings: [], omittedFindings: 0 };
  const { buildWorkbook, emptyChartFindings, findingsFromFormulaErrors, findingsFromWorkbookIssues, reviewWorkbookSpec } = await import("@vatsonai/office-compile");
  const tpl = template ? await loadTemplate(host, template, "xlsx") : null;
  if (tpl && !tpl.ok) return { ok: false, summary: tpl.error, findings: [], omittedFindings: 0 };
  const result = await buildWorkbook(withLocale(spec, "locale", locale), {
    template: tpl?.bytes,
    recalc,
    provenance: options.provenance,
    evaluate: recalc === "never" ? "never" : "auto",
    evaluateResolveFrom: options.evaluateResolveFrom ?? ironcalcResolveFrom(),
  });
  if (!result.ok && result.stage === "spec") {
    return { ok: false, summary: "The spec has errors.", today: todayLine(spec, spec.locale ?? locale), ...mergeFindings(result.issues) };
  }
  const merged = mergeFindings(
    result.ok ? [] : findingsFromFormulaErrors(result.spec, result.errors),
    result.ok ? findingsFromWorkbookIssues(result.warnings) : [],
    reviewWorkbookSpec(result.spec),
    // Charts whose formulas all come to nothing: only known once results are cached.
    result.ok && result.cachedValuesBy ? await emptyChartFindings(result.spec, result.bytes) : [],
    tpl?.ok ? await writingFindings(workbookPieces(result.spec), tpl.profile) : [],
  );
  const file = await saveFile(host, safeFilename(filename ?? result.spec.title, "xlsx", "workbook"), "xlsx", result.bytes);
  const sheets = result.spec.sheets.map((s) => s.name).join(", ");
  const charts = result.spec.sheets.reduce((n, s) => n + (s.charts?.length ?? 0), 0);
  const waterfalls = spec.sheets.reduce((n, s) => n + (s.charts?.filter((c) => c.type === "waterfall").length ?? 0), 0);
  let values: string;
  if (!result.ok) values = `${plural(result.errors.length, "formula")} evaluate to an error.`;
  else if (result.formulaCount === 0) values = "No formulas.";
  else if (result.cachedValuesBy === "libreoffice") values = `${plural(result.formulaCount, "formula")}, recalculated with LibreOffice; no formula errors.`;
  else if (result.cachedValuesBy === "ironcalc") values = `${plural(result.formulaCount, "formula")}, results filled by IronCalc (formula errors are only checked when LibreOffice is installed).`;
  else values = `${plural(result.formulaCount, "formula")}; results were not computed here, Excel computes them on open.`;
  const spills = spillCells(result.spec);
  if (spills.length && result.ok && result.formulaCount > 0) {
    values += ` ${spills.slice(0, 5).join(", ")}${spills.length > 5 ? ` and ${spills.length - 5} more` : ""} ${spills.length === 1 ? "returns" : "return"} several values: Excel fills the cells below or beside when the file opens; the values here show only the first.`;
  }
  return {
    ok: true,
    file,
    summary: `${plural(result.spec.sheets.length, "sheet")} (${sheets})${charts ? `, ${plural(charts, "chart")}` : ""}. ${values}${waterfalls ? " Waterfall charts are stacked columns over hidden helper columns (Excel's own waterfall type is not written)." : ""}${template ? ` ${templateLine(template, result.ok ? result.template?.notes : undefined)}` : ""}`,
    ...(result.ok && result.cachedValuesBy ? { values: await computedValues(result.bytes) } : {}),
    today: todayLine(result.spec, result.spec.locale),
    ...placeholdersIn(result.spec),
    ...merged,
  };
}

/** create_deck */
export async function runCreateDeck({ filename, template, spec }: CreateDeckInput, host: ToolHost, options: CreateOptions = {}): Promise<CreateOutput> {
  const locale = options.locale ?? DEFAULT_LOCALE;
  const { buildDeck, findingsFromIssues, reviewDeckSpec } = await import("@vatsonai/office-compile");
  const tpl = template ? await loadTemplate(host, template, "pptx") : null;
  if (tpl && !tpl.ok) return { ok: false, summary: tpl.error, findings: [], omittedFindings: 0 };
  // No slide render here: the images are not used, and LibreOffice is slow. preview_file draws them on request.
  const result = await buildDeck(withLocale(spec, "lang", locale), { render: "never", template: tpl?.bytes, resolveImage: hostImages(host), provenance: options.provenance });
  if (!result.ok) {
    return { ok: false, summary: "The spec has errors.", today: todayLine(spec, spec.lang ?? locale), ...mergeFindings(result.issues) };
  }
  const merged = mergeFindings(
    withoutBracketFindings(findingsFromIssues(result.warnings, "compile")),
    withoutBracketFindings(reviewDeckSpec(result.spec, { template: Boolean(tpl?.ok) })),
    tpl?.ok ? await writingFindings(deckPieces(result.spec), tpl.profile) : [],
  );
  const file = await saveFile(host, safeFilename(filename ?? result.spec.title, "pptx", "deck"), "pptx", result.bytes);
  const kinds = [...new Set(result.spec.slides.map((s) => s.kind))].join(", ");
  return {
    ok: true,
    file,
    summary: `${plural(result.spec.slides.length, "slide")}, ${result.spec.aspect} (${kinds}).${template ? ` ${templateLine(template, result.template?.notes)}` : ""}`,
    today: todayLine(result.spec, result.spec.lang),
    ...placeholdersIn(result.spec),
    ...merged,
  };
}

/** create_document */
export async function runCreateDocument({ filename, template, spec }: CreateDocumentInput, host: ToolHost, options: CreateOptions = {}): Promise<CreateOutput> {
  const locale = options.locale ?? DEFAULT_LOCALE;
  const { buildDocument } = await import("@vatsonai/office-compile");
  const tpl = template ? await loadTemplate(host, template, "docx") : null;
  if (tpl && !tpl.ok) return { ok: false, summary: tpl.error, findings: [], omittedFindings: 0 };
  // Images by file path are read here, so the compiler never touches a file system.
  const result = await buildDocument(withLocale(spec, "lang", locale), { template: tpl?.bytes, resolveImage: hostImages(host, DOCUMENT_IMAGE_TYPES), provenance: options.provenance });
  if (!result.ok) {
    return { ok: false, summary: "The spec has errors.", today: todayLine(spec, spec.lang ?? locale), ...mergeFindings(result.issues) };
  }
  const file = await saveFile(host, safeFilename(filename ?? result.spec.title, "docx", "document"), "docx", result.bytes);
  const count = (kind: string) => result.spec.blocks.filter((b) => b.kind === kind).length;
  const parts = [plural(count("heading"), "heading"), plural(count("paragraph"), "paragraph"), plural(count("list"), "list"), plural(count("table"), "table")];
  return {
    ok: true,
    file,
    summary: `${[result.spec.page.size, result.spec.page.orientation].filter(Boolean).join(" ")}, ${result.spec.lang}: ${parts.join(", ")}.${template ? ` ${templateLine(template, result.template?.notes)}` : ""}`,
    today: todayLine(result.spec, result.spec.lang),
    ...placeholdersIn(result.spec),
    ...mergeFindings(withoutBracketFindings(result.warnings), tpl?.ok ? await writingFindings(documentPieces(result.spec), tpl.profile) : []),
  };
}

/** write_csv */
export async function runWriteCsv({ filename, header, rows, delimiter, bom, locale, decimals }: WriteCsvInput, host: ToolHost, options: Pick<CreateOptions, "locale"> = {}): Promise<CreateOutput> {
  const { writeCsv } = await import("@vatsonai/office-compile");
  const bytes = writeCsv(rows, { header, delimiter, bom, locale, decimals, guardFormulas: true });
  const file = await saveFile(host, safeFilename(filename, "csv", "data"), "csv", bytes);
  const columns = rows.reduce((n, r) => Math.max(n, r.length), header?.length ?? 0);
  const widths = new Set(rows.map((r) => r.length));
  const findings =
    widths.size > 1 || (header && rows.some((r) => r.length !== header.length))
      ? [{ severity: "warning" as const, path: "rows", message: "Rows have different numbers of cells; check that columns line up" }]
      : [];
  return {
    ok: true,
    file,
    summary: `${plural(rows.length, "row")}${header ? " plus a header row" : ""}, ${plural(columns, "column")}, delimiter ${JSON.stringify(delimiter ?? ",")}.${header ? ` Header: ${header.map((h) => JSON.stringify(h)).join(", ")}. It must match the column names the person gave, character for character (case, accents, spelling, order).` : ""}`,
    today: todayLine(rows, locale ?? options.locale ?? DEFAULT_LOCALE),
    ...placeholdersIn([header ?? [], rows]),
    findings,
    omittedFindings: 0,
  };
}

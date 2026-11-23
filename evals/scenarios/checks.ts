// Deterministic expectation checks on a produced file's bytes. No model, no
// LibreOffice: page counts come from the caller (the runner renders the file),
// everything else is read from the package parts or the CSV text.

import { readText } from "@vatsonai/office-read";
import JSZip from "jszip";

import type { Expectations, FileType, Scenario } from "./types.ts";

export interface CheckItem {
  id: string;
  pass: boolean;
  detail?: string;
}

export interface CheckReport {
  pass: boolean;
  passed: number;
  total: number;
  items: CheckItem[];
  placeholders: number;
  invented: string[];
}

export interface FileFacts {
  text: string;
  /** Workbooks: numbers held by cells (cached formula results included). */
  cellNumbers: number[];
  /** Workbooks: numbers typed as literals (not formula results). */
  literalNumbers: number[];
  formulas: string[];
  /** Workbooks: text cells and chart titles (no numbers). */
  strings: string[];
  headings: string[];
  slides: number;
  charts: number;
  tables: number;
  sheets: number;
  totalsRowParts: number;
  footnotes: number;
  toc: boolean;
  tracked: boolean;
  csv: string[][] | null;
  parts: Map<string, string>;
}

const decoder = new TextDecoder();

/** Removes thousands separators between digit groups: "1,250,000", "1 250 000" and "1.250.000" become "1250000". */
export function normaliseDigits(text: string): string {
  let out = text.replace(/[   ]/g, " ");
  // A separator followed by exactly three digits and no further digit is a thousands separator.
  // A lone leading 0 ("0.025") is a decimal, not a group.
  for (let i = 0; i < 4; i++) out = out.replace(/(\d+)[, .'](\d{3})(?!\d)/g, (m, a: string, b: string) => (a === "0" ? m : a + b));
  return out;
}

function fold(text: string): string {
  return normaliseDigits(text).toLowerCase();
}

/** `a|b`: any alternative appears in the haystack (case and separators ignored). */
export function containsAny(haystack: string, entry: string): boolean {
  const hay = fold(haystack);
  return entry.split("|").some((alt) => hay.includes(fold(alt.trim())));
}

function xmlText(xml: string, sep = ""): string {
  return xml
    .replace(/<a:br\/>|<w:br\/>|<\/w:p>|<\/a:p>/g, "\n")
    .replace(/<[^>]+>/g, sep)
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, "&");
}

/** Parses CSV with quotes; the delimiter is the one of `,`, `;` and tab that the header uses most. */
export function parseCsv(text: string): string[][] {
  const body = text.replace(/^﻿/, "");
  const first = body.split(/\r?\n/, 1)[0] ?? "";
  const delims = [",", ";", "\t"];
  const delim = delims.reduce((best, d) => (first.split(d).length > first.split(best).length ? d : best), ",");
  const rows: string[][] = [];
  let row: string[] = [];
  let cell = "";
  let quoted = false;
  for (let i = 0; i < body.length; i++) {
    const ch = body[i]!;
    if (quoted) {
      if (ch === '"' && body[i + 1] === '"') {
        cell += '"';
        i++;
      } else if (ch === '"') quoted = false;
      else cell += ch;
    } else if (ch === '"') quoted = true;
    else if (ch === delim) {
      row.push(cell);
      cell = "";
    } else if (ch === "\n" || ch === "\r") {
      if (ch === "\r" && body[i + 1] === "\n") i++;
      row.push(cell);
      rows.push(row);
      row = [];
      cell = "";
    } else cell += ch;
  }
  if (cell !== "" || row.length > 0) {
    row.push(cell);
    rows.push(row);
  }
  return rows.filter((r) => r.some((c) => c.trim() !== ""));
}

async function zipParts(bytes: Uint8Array): Promise<Map<string, string>> {
  const zip = await JSZip.loadAsync(bytes);
  const parts = new Map<string, string>();
  for (const [name, entry] of Object.entries(zip.files)) {
    if (entry.dir) continue;
    if (!/\.(xml|rels)$/.test(name)) {
      parts.set(name, `binary:${(await entry.async("uint8array")).length}`);
      continue;
    }
    parts.set(name, await entry.async("string"));
  }
  return parts;
}

function sorted(names: Iterable<string>, pattern: RegExp): string[] {
  return [...names].filter((n) => pattern.test(n)).sort((a, b) => Number(a.match(/(\d+)\.xml$/)?.[1] ?? 0) - Number(b.match(/(\d+)\.xml$/)?.[1] ?? 0));
}

/** Reads what the checks need from a produced file. */
export async function fileFacts(type: FileType, bytes: Uint8Array): Promise<FileFacts> {
  const facts: FileFacts = {
    text: "",
    cellNumbers: [],
    literalNumbers: [],
    formulas: [],
    strings: [],
    headings: [],
    slides: 0,
    charts: 0,
    tables: 0,
    sheets: 0,
    totalsRowParts: 0,
    footnotes: 0,
    toc: false,
    tracked: false,
    csv: null,
    parts: new Map(),
  };
  if (type === "csv") {
    facts.text = decoder.decode(bytes);
    facts.csv = parseCsv(facts.text);
    return facts;
  }
  const parts = await zipParts(bytes);
  facts.parts = parts;
  let read = "";
  try {
    read = (await readText(bytes, { maxChars: 400_000 })).text;
  } catch {
    read = "";
  }
  facts.charts = [...parts.keys()].filter((n) => /\/charts\/chart\d+\.xml$/.test(n)).length;
  if (type === "xlsx") {
    const shared = parts.get("xl/sharedStrings.xml") ?? "";
    const strings = [...shared.matchAll(/<si>([\s\S]*?)<\/si>/g)].map((m) => xmlText(m[1]!));
    const sheetNames = sorted(parts.keys(), /^xl\/worksheets\/sheet\d+\.xml$/);
    facts.sheets = sheetNames.length;
    const cellTexts: string[] = [];
    for (const name of sheetNames) {
      const xml = parts.get(name)!;
      for (const m of xml.matchAll(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
        const attrs = m[1] ?? "";
        const inner = m[2] ?? "";
        const t = attrs.match(/\bt="([^"]*)"/)?.[1];
        const f = inner.match(/<f\b[^>]*>([\s\S]*?)<\/f>/)?.[1];
        const sharedF = /<f\b[^>]*t="shared"[^>]*\/>/.test(inner);
        if (f !== undefined || sharedF) facts.formulas.push(xmlText(f ?? "shared"));
        const v = inner.match(/<v>([\s\S]*?)<\/v>/)?.[1];
        if (t === "s" && v !== undefined) cellTexts.push(strings[Number(v)] ?? "");
        else if (t === "inlineStr") cellTexts.push(xmlText(inner));
        else if (t === "str" && v !== undefined) cellTexts.push(xmlText(v));
        else if ((t === undefined || t === "n") && v !== undefined && v !== "") {
          const n = Number(v);
          if (Number.isFinite(n)) {
            facts.cellNumbers.push(n);
            if (f === undefined && !sharedF) facts.literalNumbers.push(n);
            cellTexts.push(String(n));
          }
        }
      }
    }
    for (const [name, xml] of parts) if (/^xl\/tables\/table\d+\.xml$/.test(name) && /totalsRowCount="[1-9]"|totalsRowFunction=/.test(xml)) facts.totalsRowParts++;
    const chartTitles = [...parts].filter(([n]) => /^xl\/charts\/chart\d+\.xml$/.test(n)).map(([, x]) => xmlText(x.match(/<c:title>[\s\S]*?<\/c:title>/)?.[0] ?? "", " "));
    facts.strings = [...cellTexts.filter((c) => !/^-?\d+(\.\d+)?(e[-+]?\d+)?$/i.test(c)), ...chartTitles];
    facts.text = [read, ...cellTexts, ...chartTitles].join("\n");
  } else if (type === "docx") {
    const doc = parts.get("word/document.xml") ?? "";
    for (const p of doc.matchAll(/<w:p\b[^>]*>([\s\S]*?)<\/w:p>/g)) {
      const style = p[1]!.match(/<w:pStyle w:val="([^"]*)"/)?.[1] ?? "";
      if (/^(Heading\d|Title)$/i.test(style)) facts.headings.push(xmlText(p[1]!.replace(/<w:delText[\s\S]*?<\/w:delText>/g, "")).trim());
    }
    facts.tables = (doc.match(/<w:tbl>/g) ?? []).length;
    facts.tracked = /<w:(ins|del)\b/.test(doc);
    facts.toc = /instrText[^>]*>\s*TOC\b|w:fldSimple[^>]*w:instr="\s*TOC\b|docPartGallery w:val="Table of Contents"/.test(doc);
    const notes = parts.get("word/footnotes.xml") ?? "";
    facts.footnotes = [...notes.matchAll(/<w:footnote\b([^>]*)>/g)].filter((m) => !/w:type=/.test(m[1]!)).length;
    facts.text = read || xmlText(doc);
  } else {
    const slides = sorted(parts.keys(), /^ppt\/slides\/slide\d+\.xml$/);
    facts.slides = slides.length;
    for (const s of slides) {
      const xml = parts.get(s)!;
      facts.tables += (xml.match(/<a:tbl>/g) ?? []).length;
      const title = xml.match(/<p:sp>(?:(?!<\/p:sp>)[\s\S])*?<p:ph type="(?:title|ctrTitle)"[\s\S]*?<\/p:sp>/)?.[0];
      if (title) facts.headings.push(xmlText(title).trim());
    }
    const chartText = [...parts].filter(([n]) => /charts\/chart\d+\.xml$/.test(n)).map(([, x]) => xmlText(x, " ")).join("\n");
    facts.text = [read || slides.map((s) => xmlText(parts.get(s)!)).join("\n"), chartText].join("\n");
  }
  return facts;
}

/** Distinct `[[...]]` marks. */
export function placeholders(text: string): string[] {
  return [...new Set([...text.matchAll(/\[\[([^[\]]{1,200})\]\]/g)].map((m) => m[1]!.trim()))];
}

const SCALE: [RegExp, number][] = [
  [/^\s*(?:billion|bn|milliárd|mrd)\b/i, 1e9],
  [/^\s*(?:million|millió|m\b|mn\b|mio\b)/i, 1e6],
  [/^\s*(?:thousand|ezer|k\b|e\b)/i, 1e3],
];

function parseNumber(token: string): number {
  // After normaliseDigits a comma or dot left between digits is a decimal mark.
  return Number(token.replace(",", "."));
}

/** Every number a source text states, with scale words applied ("1.2M" also gives 1,200,000). */
export function sourceNumbers(text: string): Set<number> {
  const out = new Set<number>();
  const norm = normaliseDigits(text);
  for (const m of norm.matchAll(/\d+(?:[.,]\d+)?/g)) {
    const n = parseNumber(m[0]);
    out.add(n);
    const rest = norm.slice(m.index + m[0].length, m.index + m[0].length + 12);
    for (const [re, k] of SCALE) if (re.test(rest)) out.add(Math.round(n * k * 100) / 100);
    if (/^\s*%/.test(rest)) out.add(n / 100);
  }
  return out;
}

/** Figures in the file that no source states: 3+ digit numbers that are not a year. */
export function inventedNumbers(fileText: string, allowed: Set<number>): string[] {
  const given = [...allowed];
  const totals = tableTotals(fileText);
  let first: number[] | undefined;
  const derived = (n: number) => isDerived(n, given, (first ??= derivedValues(given)));
  const text = normaliseDigits(fileText.replace(/\[\[[^[\]]*\]\]/g, " ").replace(/\b\d{4}-\d{2}-\d{2}\b/g, " "));
  const out = new Map<string, number>();
  const shown: number[] = [];
  for (const m of text.matchAll(/(?<![\w.,])\d+(?:[.,]\d+)?(?![\w])/g)) {
    const digits = m[0].replace(/[.,]\d+$/, "");
    if (digits.length < 3) continue;
    const n = parseNumber(m[0]);
    if (Number.isInteger(n) && n >= 1900 && n <= 2100) continue;
    // "100%" is the whole, not a figure.
    if (n === 100 && /^\s*%/.test(text.slice(m.index + m[0].length))) continue;
    if ([...allowed].some((a) => Math.abs(a - n) < 0.005) || totals.some((t) => close(t, n)) || derived(n)) {
      shown.push(n);
      continue;
    }
    out.set(m[0], n);
  }
  // A difference, sum or ratio of two accepted figures the file shows (69,120 - 57,000) is derived too.
  for (const [token, n] of out) {
    if (shown.some((a, i) => shown.some((b, j) => i !== j && steps(a, b).some((w) => close(w, n))))) out.delete(token);
  }
  return [...out.keys()];
}

/** `a` shows as `n` when rounded to `n`'s decimals (1818.18 shows as 1818, 41.49 as 41.5). */
const close = (a: number, n: number) => {
  const decimals = String(n).split(".")[1]?.length ?? 0;
  return Math.abs(a - n) <= 0.5 * 10 ** -decimals + 1e-9;
};

/** Values one step of arithmetic gives from two figures: sum, difference, product, ratio, ratio as a percent. */
function steps(a: number, b: number): number[] {
  const out = [a + b, a - b, b - a, a * b];
  if (b !== 0) out.push(a / b, (100 * a) / b);
  if (a !== 0) out.push(b / a, (100 * b) / a);
  return out;
}

/**
 * Values worked out from the given figures, so a correct derived figure is not
 * counted as invented: every one-step result of two given figures, the total
 * of a run of figures listed together (a table's total), and one more step
 * from such a result with a given figure ("costs at 82% of the total").
 * A figure no such arithmetic gives is still invented.
 */
export function derivedValues(given: readonly number[]): number[] {
  const g = withShares(given).slice(0, 60);
  const first = new Set<number>(g);
  for (let i = 0; i < g.length; i++) {
    for (let j = i + 1; j < g.length; j++) for (const v of steps(g[i]!, g[j]!)) first.add(v);
    let run = g[i]!;
    for (let j = i + 1; j < Math.min(g.length, i + 12); j++) first.add((run += g[j]!));
  }
  return [...first].filter(Number.isFinite);
}

/** The given figures without zeros, each share (82% as 0.82) with its rest (0.18). */
function withShares(given: readonly number[]): number[] {
  const g = given.filter((x) => x !== 0);
  for (const x of given) if (x > 0 && x < 1) g.push(Math.round((1 - x) * 1e6) / 1e6);
  return [...new Set(g)];
}

/** True when `n` is a given figure, a derived value, or one more step from a derived value and a given figure. */
export function isDerived(n: number, given: readonly number[], first = derivedValues(given)): boolean {
  if (first.some((v) => close(v, n))) return true;
  const g = withShares(given);
  // One more step scales a derived value by a given figure ("costs at 82% of the total"); a further sum is not taken.
  for (const v of first) for (const x of g) if (v !== x && x !== 0 && [v * x, v / x, (100 * v) / x].some((w) => close(w, n))) return true;
  return false;
}

/** A unit price, rate or share column: its sum means nothing, so it is never a derived total. */
const PER_UNIT_HEADER = /\b(unit|each|per|rate|price per|day rate|hourly)\b|egységár|ár\/|%/i;

/**
 * Totals rows of the tables in a read-back text ("a | b | c" lines): a cell of
 * the last row that equals the sum of its column above it is a formula result,
 * not an invented figure. Unit price and rate columns are not summed.
 */
export function tableTotals(text: string): number[] {
  const out: number[] = [];
  const lines = normaliseDigits(text).split("\n");
  let block: string[][] = [];
  const flush = () => {
    if (block.length >= 3) {
      const [header, ...rows] = block;
      const last = rows.at(-1)!;
      for (let c = 0; c < last.length; c++) {
        if (PER_UNIT_HEADER.test(header![c] ?? "")) continue;
        const num = (cell: string | undefined) => {
          const m = /-?\d+(?:[.,]\d+)?/.exec(cell ?? "");
          return m ? parseNumber(m[0]) : null;
        };
        const total = num(last[c]);
        if (total === null) continue;
        const above = rows.slice(0, -1).map((r) => num(r[c]));
        if (above.some((v) => v !== null) && Math.abs(above.reduce<number>((a, v) => a + (v ?? 0), 0) - total) < 0.01) out.push(total);
      }
    }
    block = [];
  };
  for (const line of lines) {
    if (line.includes(" | ")) block.push(line.split(" | "));
    else flush();
  }
  flush();
  return out;
}

const HU_CHARS = /[áéíóöőúüűÁÉÍÓÖŐÚÜŰ]/g;

export interface CheckContext {
  /** Rendered page count (documents), when the runner rendered the file. */
  pages?: number;
  /** Text of the input file, for edits and input-file scenarios: its figures are not invented. */
  inputText?: string;
  /** The tool that made the file. */
  madeBy?: string;
  /** Input file bytes, to compare parts for `keepsInput`. */
  inputBytes?: Uint8Array;
}

/** Scores a produced file against a scenario's expectations. */
export async function checkScenario(scenario: Scenario, bytes: Uint8Array, ctx: CheckContext = {}): Promise<CheckReport> {
  const e: Expectations = scenario.expect;
  const f = await fileFacts(scenario.type, bytes);
  const items: CheckItem[] = [];
  const add = (id: string, pass: boolean, detail?: string) => items.push({ id, pass, ...(detail ? { detail } : {}) });

  if (e.contains) {
    const missing = e.contains.filter((c) => !containsAny(f.text, c));
    add("contains", missing.length === 0, missing.length ? `missing: ${missing.join("; ")}` : undefined);
  }
  if (e.absent) {
    const found = e.absent.filter((c) => containsAny(f.text, c));
    add("absent", found.length === 0, found.length ? `still there: ${found.join("; ")}` : undefined);
  }
  if (e.headings) {
    const heads = f.headings.join("\n");
    const missing = e.headings.filter((h) => !containsAny(heads, h));
    add("headings", missing.length === 0, missing.length ? `missing: ${missing.join("; ")} (have: ${f.headings.slice(0, 12).join(" / ")})` : undefined);
  }
  if (e.minSlides !== undefined) add("minSlides", f.slides >= e.minSlides, `${f.slides} slides`);
  if (e.maxSlides !== undefined) add("maxSlides", f.slides <= e.maxSlides, `${f.slides} slides`);
  if (e.minPages !== undefined || e.maxPages !== undefined) {
    if (ctx.pages === undefined) add("pages", false, "not rendered");
    else add("pages", (e.minPages === undefined || ctx.pages >= e.minPages) && (e.maxPages === undefined || ctx.pages <= e.maxPages), `${ctx.pages} pages`);
  }
  if (e.charts !== undefined) add("charts", e.charts === 0 ? true : f.charts >= e.charts, `${f.charts} charts`);
  if (e.formulas !== undefined) add("formulas", f.formulas.length >= e.formulas, `${f.formulas.length} formulas`);
  if (e.functions) {
    const all = f.formulas.join("\n").toUpperCase();
    const missing = e.functions.filter((fn) => !fn.split("|").some((alt) => new RegExp(`\\b${alt.trim().toUpperCase()}\\s*\\(`).test(all)));
    add("functions", missing.length === 0, missing.length ? `no formula uses ${missing.join(", ")}` : undefined);
  }
  if (e.totalsRow) {
    const sum = f.formulas.some((x) => /\b(SUM|SUBTOTAL)\s*\(/i.test(x));
    add("totalsRow", f.totalsRowParts > 0 || (sum && /\btotal|összes/i.test(f.text)), f.totalsRowParts ? "table totals row" : sum ? "SUM and a total label" : "no SUM total");
  }
  if (e.sheets !== undefined) add("sheets", f.sheets >= e.sheets, `${f.sheets} sheets`);
  if (e.results) {
    const missing = e.results.filter((r) => !r.values.some((v) => f.cellNumbers.some((n) => Math.abs(n - v) <= r.tolerance)));
    add("results", missing.length === 0, missing.length ? missing.map((r) => `no cell computes ${r.label} (${r.values[0]})`).join("; ") : undefined);
  }
  if (e.tables !== undefined) add("tables", f.tables >= e.tables, `${f.tables} tables`);
  if (e.csvHeaders) {
    const head = (f.csv?.[0] ?? []).map((h) => h.trim());
    add("csvHeaders", JSON.stringify(head) === JSON.stringify(e.csvHeaders), `got: ${head.join(",")}`);
  }
  if (e.csvRows !== undefined) {
    const rows = Math.max(0, (f.csv?.length ?? 0) - 1);
    add("csvRows", rows === e.csvRows, `${rows} rows`);
  }
  const marks = placeholders(f.text);
  if (e.minPlaceholders !== undefined) add("minPlaceholders", marks.length >= e.minPlaceholders, `${marks.length} placeholders`);
  if (e.maxPlaceholders !== undefined) add("maxPlaceholders", marks.length <= e.maxPlaceholders, marks.length ? `left: ${marks.slice(0, 6).join("; ")}` : undefined);
  let invented: string[] = [];
  if (e.noInventedNumbers) {
    const allowed = sourceNumbers([scenario.brief, ctx.inputText ?? "", ...(e.allowNumbers ?? [])].join("\n"));
    // Workbooks: figures computed by formulas are not invented; check literals and text only.
    const text = scenario.type === "xlsx" ? [...f.strings, ...f.literalNumbers.map(String)].join("\n") : f.text;
    invented = inventedNumbers(text, allowed);
    add("noInventedNumbers", invented.length === 0, invented.length ? `not in the brief: ${invented.slice(0, 10).join(", ")}` : undefined);
  }
  if (e.toc) add("toc", f.toc);
  if (e.footnotes !== undefined) add("footnotes", f.footnotes >= e.footnotes, `${f.footnotes} footnotes`);
  if (e.trackedChanges) add("trackedChanges", f.tracked);
  if (e.keepsInput) {
    const byEdit = !!ctx.madeBy && /edit_/.test(ctx.madeBy);
    let shared = 0;
    if (ctx.inputBytes && scenario.type !== "csv") {
      const before = await zipParts(ctx.inputBytes);
      for (const [name, body] of before) if (f.parts.get(name) === body) shared++;
    }
    add("keepsInput", byEdit, `${ctx.madeBy ?? "unknown tool"}, ${shared} identical parts`);
  }
  if (scenario.lang === "hu") {
    const hu = (f.text.replace(/\[\[[^[\]]*\]\]/g, "").match(HU_CHARS) ?? []).length;
    add("language", hu >= 5, `${hu} Hungarian letters`);
  }
  const passed = items.filter((i) => i.pass).length;
  return { pass: passed === items.length, passed, total: items.length, items, placeholders: marks.length, invented };
}

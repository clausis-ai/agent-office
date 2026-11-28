import JSZip from "jszip";
import { decodeXml, resolveTarget } from "./xml";

/** Spreadsheet error values a formula can evaluate to. */
export const FORMULA_ERROR_VALUES = ["#REF!", "#DIV/0!", "#NAME?", "#VALUE!", "#N/A", "#NUM!", "#NULL!"] as const;

export interface FormulaError {
  /** Sheet name as the user sees it (e.g. "Összesítő"), not the part name. */
  sheet: string;
  /** A1 address. */
  ref: string;
  /** The error value, e.g. "#DIV/0!". */
  error: string;
  /** Formula text without the leading "=", when the cell has one. */
  formula?: string;
}

export interface WorkbookScan {
  formulaCount: number;
  /** Formula cells that carry a cached `<v>`; equal to formulaCount after a recalculation. */
  cachedCount: number;
  errors: FormulaError[];
}

/** Namespace-prefix agnostic (ClosedXML writes `<x:c>`, `<x:f>`). */
const CELL_RE = /<(?:\w+:)?c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?c>)/g;
const ATTR = (attrs: string, name: string) => new RegExp(`\\b${name}="([^"]*)"`).exec(attrs)?.[1];

/** Maps worksheet part paths to their visible sheet names via workbook.xml + its rels. */
async function sheetNames(zip: JSZip): Promise<Map<string, string>> {
  const wb = (await zip.file("xl/workbook.xml")?.async("string")) ?? "";
  const rels = (await zip.file("xl/_rels/workbook.xml.rels")?.async("string")) ?? "";
  const targets = new Map<string, string>();
  for (const m of rels.matchAll(/<(?:\w+:)?Relationship\b([^>]*)\/?>/g)) {
    const id = ATTR(m[1], "Id");
    const target = ATTR(m[1], "Target");
    if (id && target) targets.set(id, resolveTarget("xl/workbook.xml", target));
  }
  const names = new Map<string, string>();
  for (const m of wb.matchAll(/<(?:\w+:)?sheet\b([^>]*)\/?>/g)) {
    const name = ATTR(m[1], "name");
    const rid = /\br:id="([^"]*)"|\b\w+:id="([^"]*)"/.exec(m[1]);
    const part = rid ? targets.get(rid[1] ?? rid[2]) : undefined;
    if (name && part) names.set(part, decodeXml(name));
  }
  return names;
}

/** Lists every error-valued cell (with its formula) and counts formulas with cached values. */
export async function scanWorkbook(bytes: Uint8Array): Promise<WorkbookScan> {
  const zip = await JSZip.loadAsync(bytes);
  const names = await sheetNames(zip);
  const parts = Object.keys(zip.files)
    .filter((n) => /^xl\/worksheets\/[^/]+\.xml$/.test(n))
    .sort((a, b) => a.localeCompare(b, "en", { numeric: true }));
  const scan: WorkbookScan = { formulaCount: 0, cachedCount: 0, errors: [] };
  for (const part of parts) {
    const xml = await zip.file(part)!.async("string");
    const sheet = names.get(part) ?? part.split("/").pop()!.replace(/\.xml$/, "");
    for (const m of xml.matchAll(CELL_RE)) {
      const attrs = m[1];
      const body = m[2] ?? "";
      const f = /<(?:\w+:)?f\b[^>]*?(?:\/>|>([\s\S]*?)<\/(?:\w+:)?f>)/.exec(body);
      const v = /<(?:\w+:)?v>([\s\S]*?)<\/(?:\w+:)?v>/.exec(body);
      if (f) {
        scan.formulaCount++;
        if (v) scan.cachedCount++;
      }
      if (ATTR(attrs, "t") === "e") {
        scan.errors.push({
          sheet,
          ref: ATTR(attrs, "r") ?? "?",
          error: v ? decodeXml(v[1]) : "#?",
          ...(f?.[1] ? { formula: decodeXml(f[1]) } : {}),
        });
      }
    }
  }
  return scan;
}

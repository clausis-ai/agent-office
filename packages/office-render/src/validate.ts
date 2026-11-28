import { XMLValidator } from "fast-xml-parser";
import JSZip from "jszip";
import { zipProblem } from "./zip-guard";
import { semanticIssues, type SemanticIssueCode } from "./semantic";
import { relsSourcePart, resolveTarget } from "./xml";

export type OfficeKind = "docx" | "xlsx" | "pptx";

export type PackageIssueCode =
  | "zip_unreadable"
  | "missing_content_types"
  | "missing_main_part"
  | "bad_xml"
  | "broken_relationship"
  | "uncovered_part"
  | "stale_content_type_override"
  | "duplicate_shape_id"
  | SemanticIssueCode;

export interface PackageIssue {
  code: PackageIssueCode;
  /** "error": Office may refuse or repair the file; "warning": tolerated, but a compiler should not emit it. */
  severity: "error" | "warning";
  part?: string;
  detail: string;
}

export interface PackageReport {
  /** True when no issue has severity "error". */
  ok: boolean;
  kind: OfficeKind | null;
  issues: PackageIssue[];
}

const MAIN_PART: Record<OfficeKind, string> = {
  docx: "word/document.xml",
  xlsx: "xl/workbook.xml",
  pptx: "ppt/presentation.xml",
};

const BAD_XML_CHAR = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]|[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/;
const BAD_XML_REF = /&#(?:x0*(?:[0-8bcef]|1[0-9a-f]|d[89a-f][0-9a-f]{2}|fff[ef])|0*(?:[0-8]|1[124-9]|2[0-9]|3[01]|5529[6-9]|55[3-9][0-9]{2}|56[0-9]{3}|57[0-2][0-9]{2}|573[0-3][0-9]|5734[0-3]|6553[45]));/i;

function detectKind(parts: Set<string>): OfficeKind | null {
  for (const [kind, main] of Object.entries(MAIN_PART) as [OfficeKind, string][]) {
    if (parts.has(main)) return kind;
  }
  return null;
}

/**
 * Structural sanity of an OPC package, independent of the writer: the zip opens, every XML part
 * is well-formed, every internal relationship target exists, every part has a content type, no
 * content-type override points at a missing part, and pptx shape ids are unique per slide. Then the
 * cross-part rules Office enforces on open (see `semantic.ts`): relationship ids, content types,
 * sheet and defined names, cell order, shared string and style indexes, merges, chart axes and
 * series references, Word numbering, styles and drawing ids, slide ids.
 */
export async function validatePackage(bytes: Uint8Array, expected?: OfficeKind): Promise<PackageReport> {
  let zip: JSZip;
  const problem = zipProblem(bytes);
  if (problem) return { ok: false, kind: null, issues: [{ code: "zip_unreadable", severity: "error", detail: problem }] };
  try {
    zip = await JSZip.loadAsync(bytes, { checkCRC32: true });
  } catch (e) {
    return {
      ok: false,
      kind: null,
      issues: [{ code: "zip_unreadable", severity: "error", detail: e instanceof Error ? e.message : String(e) }],
    };
  }
  const parts = new Set(Object.keys(zip.files).filter((n) => !zip.files[n].dir));
  const issues: PackageIssue[] = [];
  const kind = detectKind(parts);
  const text = new Map<string, string>();
  for (const p of parts) {
    if (p.endsWith(".xml") || p.endsWith(".rels")) text.set(p, await zip.file(p)!.async("string"));
  }

  if (expected && kind !== expected) {
    issues.push({ code: "missing_main_part", severity: "error", part: MAIN_PART[expected], detail: `not a ${expected} package` });
  } else if (!kind) {
    issues.push({ code: "missing_main_part", severity: "error", detail: "no docx/xlsx/pptx main part" });
  }

  for (const [p, xml] of text) {
    const res = XMLValidator.validate(xml);
    if (res !== true) {
      issues.push({ code: "bad_xml", severity: "error", part: p, detail: `${res.err.msg} (line ${res.err.line})` });
      continue;
    }
    // XML 1.0 forbids most control characters, U+FFFE/U+FFFF and unpaired surrogates even when escaped as &#...;.
    const bad = BAD_XML_CHAR.exec(xml) ?? BAD_XML_REF.exec(xml);
    if (bad) {
      const code = bad[0].startsWith("&#") ? bad[0] : `U+${bad[0].codePointAt(0)!.toString(16).toUpperCase().padStart(4, "0")}`;
      issues.push({ code: "bad_xml", severity: "error", part: p, detail: `character ${code} is not allowed in XML (offset ${bad.index})` });
    }
  }

  for (const [p, xml] of text) {
    if (!p.endsWith(".rels")) continue;
    const source = relsSourcePart(p);
    for (const m of xml.matchAll(/<(?:\w+:)?Relationship\b([^>]*)\/?>/g)) {
      if (/\bTargetMode="External"/.test(m[1])) continue;
      const target = /\bTarget="([^"]*)"/.exec(m[1])?.[1];
      if (!target) continue;
      const full = resolveTarget(source, decodeURI(target));
      if (!parts.has(full)) {
        issues.push({ code: "broken_relationship", severity: "error", part: p, detail: `${target} -> ${full} missing` });
      }
    }
  }

  const ct = text.get("[Content_Types].xml");
  if (!ct) {
    issues.push({ code: "missing_content_types", severity: "error", detail: "[Content_Types].xml missing" });
  } else {
    const defaults = new Set([...ct.matchAll(/<(?:\w+:)?Default\b[^>]*\bExtension="([^"]+)"/g)].map((m) => m[1].toLowerCase()));
    const overrides = new Set([...ct.matchAll(/<(?:\w+:)?Override\b[^>]*\bPartName="([^"]+)"/g)].map((m) => decodeURI(m[1]).replace(/^\//, "")));
    for (const o of overrides) {
      if (!parts.has(o)) {
        issues.push({ code: "stale_content_type_override", severity: "warning", part: o, detail: "override for a part that does not exist" });
      }
    }
    for (const p of parts) {
      if (p === "[Content_Types].xml" || overrides.has(p)) continue;
      const ext = p.includes(".") ? p.slice(p.lastIndexOf(".") + 1).toLowerCase() : "";
      if (!defaults.has(ext)) issues.push({ code: "uncovered_part", severity: "error", part: p, detail: "no content type" });
    }
  }

  if (kind === "pptx") {
    for (const [p, xml] of text) {
      if (!/^ppt\/slides\/slide\d+\.xml$/.test(p)) continue;
      const ids = [...xml.matchAll(/<p:cNvPr\b[^>]*\bid="(\d+)"/g)].map((m) => m[1]);
      const dupes = [...new Set(ids.filter((id, i) => ids.indexOf(id) !== i))];
      if (dupes.length) {
        issues.push({ code: "duplicate_shape_id", severity: "error", part: p, detail: `duplicate cNvPr id ${dupes.join(", ")}` });
      }
    }
  }

  if (!issues.some((i) => i.code === "bad_xml")) issues.push(...semanticIssues(kind, text, parts));

  return { ok: !issues.some((i) => i.severity === "error"), kind, issues };
}

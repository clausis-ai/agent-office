import type { Package } from "./package";

// Helpers the three template mappers share.

const OFFICE_DOCUMENT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument";

/** The package's main part (document.xml, presentation.xml, workbook.xml). */
export async function mainPart(pkg: Package): Promise<string | null> {
  return (await pkg.rels("")).find((r) => r.type === OFFICE_DOCUMENT)?.target ?? null;
}

/** A template (.dotx, .potx, .xltx) becomes a document of the plain kind. */
export async function setMainContentType(pkg: Package, part: string, type: string): Promise<void> {
  const current = await pkg.contentType(part);
  if (current !== type) await pkg.setOverride(part, type);
}

const escapeXml = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");

/**
 * Core properties of the output: our title and language; the template's author,
 * last editor, description, subject and keywords are dropped (they describe
 * the template, not the new file).
 */
export async function setCoreProperties(pkg: Package, title: string | undefined, lang: string | undefined): Promise<void> {
  const part = "docProps/core.xml";
  let xml = await pkg.text(part);
  if (!xml) return;
  for (const tag of ["dc:creator", "cp:lastModifiedBy", "dc:description", "dc:subject", "cp:keywords", "dc:title", "dc:language", "cp:category"]) {
    xml = xml.replace(new RegExp(`<${tag}\\s*/>|<${tag}\\b[^>]*>[\\s\\S]*?</${tag}>`, "g"), "");
  }
  const add = [title ? `<dc:title>${escapeXml(title)}</dc:title>` : "", lang ? `<dc:language>${escapeXml(lang)}</dc:language>` : ""].join("");
  if (!/xmlns:dc=/.test(xml)) xml = xml.replace(/<cp:coreProperties\b/, '<cp:coreProperties xmlns:dc="http://purl.org/dc/elements/1.1/"');
  pkg.set(part, xml.replace("</cp:coreProperties>", () => `${add}</cp:coreProperties>`));
}

/** Top-level block elements of a Word body (paragraphs, tables, sdt), without the final sectPr. */
export function bodyBlocks(documentXml: string): string[] {
  const body = /<w:body\b[^>]*>([\s\S]*)<\/w:body>/.exec(documentXml)?.[1] ?? "";
  const out: string[] = [];
  const re = /<(\/?)w:(p|tbl|sdt|sectPr)\b[^>]*?(\/?)>/g;
  let depth = 0;
  let start = -1;
  let top = "";
  for (const m of body.matchAll(re)) {
    const closing = m[1] === "/";
    const self = m[3] === "/";
    const name = m[2]!;
    if (depth === 0 && !closing) {
      if (name === "sectPr") break;
      start = m.index!;
      top = name;
      if (self) {
        out.push(m[0]);
        continue;
      }
      depth = 1;
      continue;
    }
    if (depth > 0 && name === top) {
      if (closing) depth--;
      else if (!self) depth++;
      if (depth === 0) out.push(body.slice(start, m.index! + m[0].length));
    }
  }
  return out;
}

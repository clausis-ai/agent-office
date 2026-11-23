import JSZip from "jszip";

export interface FixtureCell {
  ref: string;
  value?: number | string;
  formula?: string;
  /** Cached value written next to the formula; writers like rust_xlsxwriter store 0. */
  cached?: number;
  /** 1 = `#,##0 "Ft"` */
  style?: number;
}

const esc = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

function cellXml(c: FixtureCell): string {
  const s = c.style ? ` s="${c.style}"` : "";
  if (c.formula !== undefined) {
    const v = c.cached === undefined ? "" : `<v>${c.cached}</v>`;
    return `<c r="${c.ref}"${s}><f>${esc(c.formula)}</f>${v}</c>`;
  }
  if (typeof c.value === "string") return `<c r="${c.ref}"${s} t="inlineStr"><is><t>${esc(c.value)}</t></is></c>`;
  return `<c r="${c.ref}"${s}><v>${c.value}</v></c>`;
}

function sheetXml(cells: FixtureCell[]): string {
  const rows = new Map<number, FixtureCell[]>();
  for (const c of cells) {
    const r = Number(/\d+/.exec(c.ref)![0]);
    rows.set(r, [...(rows.get(r) ?? []), c]);
  }
  const body = [...rows.entries()]
    .sort(([a], [b]) => a - b)
    .map(([r, cs]) => `<row r="${r}">${cs.map(cellXml).join("")}</row>`)
    .join("");
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cols><col min="1" max="3" width="22" customWidth="1"/></cols><sheetData>${body}</sheetData></worksheet>`;
}

/** Minimal hand-written xlsx: one sheet per entry, styles with a forint number format. */
export async function buildXlsx(sheets: { name: string; cells: FixtureCell[] }[]): Promise<JSZip> {
  const zip = new JSZip();
  zip.file(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>${sheets
      .map(
        (_, i) =>
          `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`,
      )
      .join("")}</Types>`,
  );
  zip.file(
    "_rels/.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
  );
  zip.file(
    "xl/workbook.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>${sheets
      .map((s, i) => `<sheet name="${esc(s.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`)
      .join("")}</sheets></workbook>`,
  );
  zip.file(
    "xl/_rels/workbook.xml.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${sheets
      .map(
        (_, i) =>
          `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`,
      )
      .join(
        "",
      )}<Relationship Id="rIdS" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`,
  );
  zip.file(
    "xl/styles.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="#,##0 &quot;Ft&quot;"/></numFmts><fonts count="1"><font><sz val="11"/><name val="Arial"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs></styleSheet>`,
  );
  sheets.forEach((s, i) => zip.file(`xl/worksheets/sheet${i + 1}.xml`, sheetXml(s.cells)));
  return zip;
}

export const toBytes = (zip: JSZip) => zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });

/**
 * Two sheets, accented names, every formula with a stale cached 0 (as rust_xlsxwriter writes):
 * one division by zero, one unknown function, one cross-sheet reference to a missing sheet,
 * and two good formulas whose real values are 20 and 31 937 500.
 */
export function brokenWorkbook() {
  return buildXlsx([
    {
      name: "Feltevések",
      cells: [
        { ref: "A1", value: "Egységár" },
        { ref: "B1", value: 12500 },
        { ref: "A2", value: "Darab" },
        { ref: "B2", value: 2555 },
        { ref: "A3", value: "Nulla" },
        { ref: "B3", value: 0 },
      ],
    },
    {
      name: "Összesítő",
      cells: [
        { ref: "A1", value: "Árbevétel" },
        { ref: "B1", formula: "Feltevések!B1*Feltevések!B2", cached: 0, style: 1 },
        { ref: "A2", value: "Dupla" },
        { ref: "B2", formula: "10*2", cached: 0 },
        { ref: "A3", value: "Osztás" },
        { ref: "B3", formula: "B2/Feltevések!B3", cached: 0 },
        { ref: "A4", value: "Ismeretlen" },
        { ref: "B4", formula: "NEMLETEZO(1)", cached: 0 },
        { ref: "A5", value: "Hiányzó lap" },
        { ref: "B5", formula: "Nincs!A1+1", cached: 0 },
      ],
    },
  ]);
}

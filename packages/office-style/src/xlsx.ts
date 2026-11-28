import { relationships, relsPathOf, type ZipArchive } from "@vatsonai/office-read";
import { byNumber } from "./pptx";
import type { Theme, WorkbookLook } from "./profile";
import { drawingColor, themeColor } from "./theme";
import type { WritingSample } from "./writing";
import { attr, attrOf, decodeXml, element, elements, hex, onOff, openTag, round } from "./xml";

// Excel: the default font, the header row look of the first visible sheet,
// the number formats the cells use, column width habits, named cell styles,
// table styles and chart colours. Text: header cells as headings, longer
// strings as paragraphs, all strings scanned for date and number formats.

/** Built-in number formats a workbook may use without declaring them. */
const BUILTIN_FORMATS: Record<number, string> = {
  0: "General",
  1: "0",
  2: "0.00",
  3: "#,##0",
  4: "#,##0.00",
  9: "0%",
  10: "0.00%",
  11: "0.00E+00",
  14: "m/d/yyyy",
  15: "d-mmm-yy",
  16: "d-mmm",
  17: "mmm-yy",
  18: "h:mm AM/PM",
  20: "h:mm",
  22: "m/d/yyyy h:mm",
  37: "#,##0 ;(#,##0)",
  38: "#,##0 ;[Red](#,##0)",
  39: "#,##0.00;(#,##0.00)",
  40: "#,##0.00;[Red](#,##0.00)",
  49: "@",
};

export interface XlsxStyles {
  fonts: string[];
  fills: string[];
  borders: string[];
  numFmts: Map<number, string>;
  cellXfs: string[];
}

export function readXlsxStyles(xml: string | null): XlsxStyles {
  const s = xml ?? "";
  const numFmts = new Map<number, string>();
  for (const t of elements(element(s, "numFmts") ?? "", "numFmt")) numFmts.set(Number(attr(t, "numFmtId")), attr(t, "formatCode") ?? "");
  return {
    fonts: elements(element(s, "fonts") ?? "", "font"),
    fills: elements(element(s, "fills") ?? "", "fill"),
    borders: elements(element(s, "borders") ?? "", "border"),
    numFmts,
    cellXfs: elements(element(s, "cellXfs") ?? "", "xf"),
  };
}

/** An SpreadsheetML colour element (`rgb`, `theme`, `indexed`) as hex. */
export function sheetColor(tag: string | null, theme: Theme | null): string | null {
  if (!tag) return null;
  const rgb = attr(tag, "rgb");
  if (rgb) return hex(rgb);
  const t = attr(tag, "theme");
  if (t !== undefined && theme) {
    // SpreadsheetML theme indexes: 0 lt1, 1 dk1, 2 lt2, 3 dk2, 4..9 accent1..6, 10 hlink.
    const slots = ["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink"];
    return themeColor(theme, slots[Number(t)] ?? "dk1");
  }
  const indexed = attr(tag, "indexed");
  if (indexed === "64" || indexed === "8") return "000000";
  if (indexed === "9") return "FFFFFF";
  return null;
}

export function fontOf(font: string | undefined, theme: Theme | null) {
  const f = font ?? "";
  const sz = attrOf(f, "sz", "val");
  return {
    name: attrOf(f, "name", "val") ?? null,
    sizePt: sz ? Number(sz) : null,
    color: sheetColor(openTag(f, "color"), theme),
    bold: onOffSheet(f, "b"),
    italic: onOffSheet(f, "i"),
  };
}

function onOffSheet(xml: string, name: string): boolean {
  const tag = openTag(xml, name);
  if (!tag) return false;
  const v = attr(tag, "val");
  return v === undefined || !/^(0|false)$/i.test(v);
}

export function fillColor(fill: string | undefined, theme: Theme | null): string | null {
  const p = element(fill ?? "", "patternFill");
  if (!p || attr(openTag(p, "patternFill") ?? "", "patternType") === "none") return null;
  return sheetColor(openTag(p, "fgColor"), theme);
}

function borderName(border: string | undefined): string | null {
  if (!border) return null;
  const side = (s: string) => attrOf(border, s, "style");
  const bottom = side("bottom");
  const top = side("top");
  if (bottom && top) return `top ${top}, bottom ${bottom}`;
  if (bottom) return `bottom ${bottom}`;
  if (top) return `top ${top}`;
  return null;
}

export interface XlsxExtract {
  look: WorkbookLook;
  sample: WritingSample;
}

export function extractXlsx(zip: ZipArchive, theme: Theme | null): XlsxExtract {
  const stylesXml = zip.text("xl/styles.xml");
  const st = readXlsxStyles(stylesXml);
  const strings = elements(zip.text("xl/sharedStrings.xml") ?? "", "si").map((si) =>
    [...si.matchAll(/<t(?:\s[^>]*)?>([^<]*)<\/t>/g)].map((m) => decodeXml(m[1]!)).join(""),
  );

  const wb = zip.text("xl/workbook.xml") ?? "";
  const rels = relationships(zip.text(relsPathOf("xl/workbook.xml")), "xl/workbook.xml");
  const sheets = elements(element(wb, "sheets") ?? "", "sheet").map((t) => ({
    hidden: (attr(t, "state") ?? "visible") !== "visible",
    part: rels.get(attr(t, "r:id") ?? "")?.target ?? null,
  }));

  const formatUse = new Map<string, number>();
  const widths: number[] = [];
  const headings: string[] = [];
  const paragraphs: string[] = [];
  const other: string[] = [];
  let headerRow: WorkbookLook["headerRow"] = null;

  const cellText = (c: string): string | null => {
    const t = attr(openTag(c, "c") ?? "", "t");
    if (t === "s") return strings[Number(/<v>([^<]*)<\/v>/.exec(c)?.[1] ?? -1)] ?? null;
    if (t === "inlineStr") return [...c.matchAll(/<t(?:\s[^>]*)?>([^<]*)<\/t>/g)].map((m) => decodeXml(m[1]!)).join("");
    if (t === "str") return decodeXml(/<v>([^<]*)<\/v>/.exec(c)?.[1] ?? "");
    return null;
  };

  for (const sheet of sheets) {
    if (!sheet.part) continue;
    const xml = zip.text(sheet.part) ?? "";
    for (const col of elements(element(xml, "cols") ?? "", "col")) {
      const w = Number(attr(col, "width"));
      if (Number.isFinite(w) && w > 0) widths.push(w);
    }
    const rows = elements(element(xml, "sheetData") ?? "", "row");
    for (const row of rows) {
      const cells = elements(row, "c");
      const texts = cells.map(cellText);
      for (const c of cells) {
        const s = Number(attr(openTag(c, "c") ?? "", "s") ?? 0);
        const xf = st.cellXfs[s];
        const id = Number(attr(openTag(xf ?? "", "xf") ?? "", "numFmtId") ?? 0);
        if (id === 0 || !/<v>/.test(c) || cellText(c) !== null) continue;
        const code = st.numFmts.get(id) ?? BUILTIN_FORMATS[id];
        if (code) formatUse.set(code, (formatUse.get(code) ?? 0) + 1);
      }
      for (const t of texts) {
        if (!t) continue;
        other.push(t);
        if (t.split(/\s+/).length >= 6) paragraphs.push(t);
      }
      // The header row: the first row of a visible sheet with two or more text cells and a row under it.
      if (!headerRow && !sheet.hidden && texts.filter((t) => t && t.trim()).length >= 2 && rows.indexOf(row) < rows.length - 1) {
        const first = cells[texts.findIndex((t) => t && t.trim())]!;
        const xf = st.cellXfs[Number(attr(openTag(first, "c") ?? "", "s") ?? 0)] ?? "";
        const xfTag = openTag(xf, "xf") ?? "";
        const font = fontOf(st.fonts[Number(attr(xfTag, "fontId") ?? 0)], theme);
        headerRow = {
          bold: font.bold,
          italic: font.italic,
          fontColor: font.color,
          fill: fillColor(st.fills[Number(attr(xfTag, "fillId") ?? 0)], theme),
          border: borderName(st.borders[Number(attr(xfTag, "borderId") ?? 0)]),
        };
        headings.push(...texts.filter((t): t is string => !!t && t.trim().length > 0));
      }
    }
  }

  const sorted = [...widths].sort((a, b) => a - b);
  const cellStyles = elements(element(stylesXml ?? "", "cellStyles") ?? "", "cellStyle")
    .map((t) => attr(t, "name") ?? "")
    .filter((n) => n && n !== "Normal");
  const tableStyles = [
    ...new Set(
      zip.names
        .filter((n) => /^xl\/tables\/table\d+\.xml$/.test(n))
        .sort(byNumber)
        .map((n) => attrOf(zip.text(n), "tableStyleInfo", "name"))
        .filter((n): n is string => !!n),
    ),
  ];
  const chartColors: string[] = [];
  for (const part of zip.names.filter((n) => /^xl\/charts\/chart\d+\.xml$/.test(n)).sort(byNumber)) {
    for (const ser of elements(zip.text(part) ?? "", "c:ser")) {
      const c = drawingColor(element(element(ser, "c:spPr"), "a:solidFill") ?? element(element(ser, "c:spPr"), "a:ln"), theme);
      if (c && !chartColors.includes(c)) chartColors.push(c);
    }
  }
  const def = fontOf(st.fonts[0], theme);

  return {
    look: {
      defaultFont: { name: def.name, sizePt: def.sizePt, color: def.color },
      headerRow,
      numberFormats: [...formatUse].sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0])).map(([code]) => code).slice(0, 12),
      columnWidths: sorted.length
        ? { min: round(sorted[0]!), median: round(sorted[Math.floor((sorted.length - 1) / 2)]!), max: round(sorted[sorted.length - 1]!), count: sorted.length }
        : null,
      cellStyles,
      tableStyles,
      chartColors: chartColors.slice(0, 8),
    },
    sample: { headings, paragraphs, bullets: [], other, declaredLangs: [] },
  };
}

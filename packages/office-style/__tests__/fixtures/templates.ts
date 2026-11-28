import JSZip from "jszip";

// Template fixtures, built from hand-written XML in the tests (nothing is
// downloaded). Each one looks like a file a company's own Office would save:
//
// - corporateDocx: custom theme (Georgia / Verdana, burgundy and gold), heading
//   styles with non-English ids ("berschrift1", named "heading 1") and outline
//   numbering, gold square bullets, burgundy numbers, a custom table style,
//   header and footer with page fields, A4 with a 30 mm left margin, and
//   sample text in plain English.
// - darkPptx: a 10 x 5.625 in deck, dark master (colour map swaps text and
//   background), an accent bar on the master, five named and typed layouts and
//   two sample slides that must not survive into a generated deck.
// - harborXlsx: custom theme, Verdana 9 default font, a green header row with
//   white bold text, a named cell style, EUR and dd.mm.yyyy formats, a table.

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main";
const NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const NS_S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships";

export interface ThemeInput {
  name: string;
  major: string;
  minor: string;
  colors: Record<"dk1" | "lt1" | "dk2" | "lt2" | "accent1" | "accent2" | "accent3" | "accent4" | "accent5" | "accent6" | "hlink" | "folHlink", string>;
}

export function themeXml(t: ThemeInput): string {
  const slot = (k: keyof ThemeInput["colors"]) => `<a:${k}><a:srgbClr val="${t.colors[k]}"/></a:${k}>`;
  const fill = (n: number) => `<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>`.repeat(n);
  const line = `<a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>`.repeat(3);
  return `${XML}<a:theme xmlns:a="${NS_A}" name="${t.name}"><a:themeElements><a:clrScheme name="${t.name}">${(["dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"] as const).map(slot).join("")}</a:clrScheme><a:fontScheme name="${t.name}"><a:majorFont><a:latin typeface="${t.major}"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="${t.minor}"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme><a:fmtScheme name="${t.name}"><a:fillStyleLst>${fill(3)}</a:fillStyleLst><a:lnStyleLst>${line}</a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst>${fill(3)}</a:bgFillStyleLst></a:fmtScheme></a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>`;
}

const rels = (items: [id: string, type: string, target: string][]) =>
  `${XML}<Relationships xmlns="${PKG_REL}">${items.map(([id, type, target]) => `<Relationship Id="${id}" Type="${type.startsWith("http") ? type : `${REL}/${type}`}" Target="${target}"/>`).join("")}</Relationships>`;

const core = (title: string) =>
  `${XML}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>${title}</dc:title><dc:creator>Template Author</dc:creator><cp:lastModifiedBy>Template Author</cp:lastModifiedBy><dc:description>Internal template notes</dc:description></cp:coreProperties>`;

async function zipOf(files: Record<string, string>): Promise<Uint8Array> {
  const zip = new JSZip();
  for (const [name, text] of Object.entries(files)) zip.file(name, text);
  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}

// ---------------------------------------------------------------- Word

export const CORPORATE_THEME: ThemeInput = {
  name: "Northwind",
  major: "Georgia",
  minor: "Verdana",
  colors: { dk1: "222222", lt1: "FFFFFF", dk2: "3B3B58", lt2: "EDE8E0", accent1: "7A1F3D", accent2: "C9A227", accent3: "4F6D7A", accent4: "8C8C8C", accent5: "B5651D", accent6: "2F4F4F", hlink: "7A1F3D", folHlink: "4F6D7A" },
};

const wp = (style: string | null, text: string, extra = "") =>
  `<w:p>${style || extra ? `<w:pPr>${style ? `<w:pStyle w:val="${style}"/>` : ""}${extra}</w:pPr>` : ""}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

export async function corporateDocx(): Promise<Uint8Array> {
  const styles = `${XML}<w:styles xmlns:w="${NS_W}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi" w:eastAsiaTheme="minorHAnsi" w:cstheme="minorBidi"/><w:sz w:val="20"/><w:szCs w:val="20"/><w:lang w:val="en-GB"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="288" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>
<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:spacing w:after="240"/></w:pPr><w:rPr><w:rFonts w:asciiTheme="majorHAnsi" w:hAnsiTheme="majorHAnsi"/><w:color w:val="7A1F3D"/><w:sz w:val="56"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Subtitle"><w:name w:val="Subtitle"/><w:basedOn w:val="Normal"/><w:qFormat/><w:rPr><w:i/><w:color w:val="4F6D7A"/><w:sz w:val="26"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="berschrift1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:numPr><w:numId w:val="3"/></w:numPr><w:spacing w:before="360" w:after="120"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:rFonts w:asciiTheme="majorHAnsi" w:hAnsiTheme="majorHAnsi"/><w:b/><w:color w:val="7A1F3D"/><w:sz w:val="36"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="berschrift2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:numPr><w:ilvl w:val="1"/><w:numId w:val="3"/></w:numPr><w:spacing w:before="240" w:after="80"/><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:rFonts w:asciiTheme="majorHAnsi" w:hAnsiTheme="majorHAnsi"/><w:b/><w:color w:val="3B3B58"/><w:sz w:val="26"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="ListBullet"><w:name w:val="List Bullet"/><w:basedOn w:val="Normal"/><w:pPr><w:numPr><w:numId w:val="1"/></w:numPr><w:spacing w:after="60"/></w:pPr></w:style>
<w:style w:type="paragraph" w:styleId="ListNumber"><w:name w:val="List Number"/><w:basedOn w:val="Normal"/><w:pPr><w:numPr><w:numId w:val="2"/></w:numPr><w:spacing w:after="60"/></w:pPr></w:style>
<w:style w:type="paragraph" w:styleId="Caption"><w:name w:val="caption"/><w:basedOn w:val="Normal"/><w:rPr><w:i/><w:color w:val="4F6D7A"/><w:sz w:val="16"/></w:rPr></w:style>
<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/></w:style>
<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>
<w:style w:type="table" w:styleId="NorthwindTable"><w:name w:val="Northwind Table"/><w:basedOn w:val="TableNormal"/><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="8" w:space="0" w:color="7A1F3D"/><w:bottom w:val="single" w:sz="8" w:space="0" w:color="7A1F3D"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="C9A227"/></w:tblBorders><w:tblCellMar><w:top w:w="40" w:type="dxa"/><w:left w:w="100" w:type="dxa"/><w:bottom w:w="40" w:type="dxa"/><w:right w:w="100" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblStylePr w:type="firstRow"><w:rPr><w:b/><w:color w:val="FFFFFF"/></w:rPr><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="7A1F3D"/></w:tcPr></w:tblStylePr></w:style>
</w:styles>`;
  const lvl = (ilvl: number, fmt: string, text: string, rPr: string, indent: number, pStyle = "") =>
    `<w:lvl w:ilvl="${ilvl}"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/>${pStyle ? `<w:pStyle w:val="${pStyle}"/>` : ""}<w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${indent}" w:hanging="360"/></w:pPr><w:rPr>${rPr}</w:rPr></w:lvl>`;
  const numbering = `${XML}<w:numbering xmlns:w="${NS_W}">
<w:abstractNum w:abstractNumId="10"><w:multiLevelType w:val="hybridMultilevel"/>${lvl(0, "bullet", "■", '<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:color w:val="C9A227"/>', 360)}${lvl(1, "bullet", "–", '<w:color w:val="C9A227"/>', 720)}</w:abstractNum>
<w:abstractNum w:abstractNumId="11"><w:multiLevelType w:val="hybridMultilevel"/>${lvl(0, "decimal", "%1.", '<w:b/><w:color w:val="7A1F3D"/>', 360)}${lvl(1, "lowerLetter", "%2)", '<w:color w:val="7A1F3D"/>', 720)}</w:abstractNum>
<w:abstractNum w:abstractNumId="12"><w:multiLevelType w:val="multilevel"/>${lvl(0, "decimal", "%1", '<w:color w:val="7A1F3D"/>', 432, "berschrift1")}${lvl(1, "decimal", "%1.%2", '<w:color w:val="3B3B58"/>', 576, "berschrift2")}</w:abstractNum>
<w:num w:numId="1"><w:abstractNumId w:val="10"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="11"/></w:num><w:num w:numId="3"><w:abstractNumId w:val="12"/></w:num>
</w:numbering>`;
  const hdr = `${XML}<w:hdr xmlns:w="${NS_W}" xmlns:r="${NS_R}">${wp(null, "Northwind Advisory | Confidential", '<w:jc w:val="right"/>')}</w:hdr>`;
  const ftr = `${XML}<w:ftr xmlns:w="${NS_W}" xmlns:r="${NS_R}"><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t xml:space="preserve">Page </w:t></w:r><w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple><w:r><w:t xml:space="preserve"> of </w:t></w:r><w:fldSimple w:instr=" NUMPAGES "><w:r><w:t>3</w:t></w:r></w:fldSimple></w:p></w:ftr>`;
  const cell = (text: string) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${wp(null, text, '<w:spacing w:after="0"/>')}</w:tc>`;
  const body = [
    wp("Title", "Market entry assessment"),
    wp("Subtitle", "Prepared for the board, 14 March 2026"),
    wp("berschrift1", "Executive summary"),
    wp(null, "We recommend entering the Nordic market in the second half of the year. Our analysis shows steady demand and moderate competition. The client should secure a local distribution partner before launch. We estimate first-year revenue of EUR 1,250,000 at a margin of 18%."),
    wp(null, "The recommendation rests on three findings. Each finding is supported by interviews with twelve distributors. Detailed figures are given in the appendix."),
    wp("berschrift2", "Key findings"),
    wp("ListBullet", "Stable demand across all three countries"),
    wp("ListBullet", "Moderate price pressure from two regional competitors"),
    wp("ListBullet", "Distribution partner required for retail access"),
    wp("berschrift2", "Market size by country"),
    `<w:tbl><w:tblPr><w:tblStyle w:val="NorthwindTable"/><w:tblW w:w="5000" w:type="pct"/><w:tblLook w:firstRow="1" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${cell("Country")}${cell("Market size (EUR m)")}</w:tr><w:tr>${cell("Sweden")}${cell("412.5")}</w:tr><w:tr>${cell("Norway")}${cell("268.0")}</w:tr></w:tbl>`,
    wp("Caption", "Source: distributor interviews, 2026"),
    wp("berschrift1", "Next steps"),
    wp(null, "We will present the partner shortlist at the next board meeting. The board should approve the budget by 30 April 2026. The project team will then start negotiations with the two preferred partners."),
    wp("ListNumber", "Approve the entry budget"),
    wp("ListNumber", "Confirm the partner shortlist"),
    wp("ListNumber", "Start negotiations in May"),
    `<w:sectPr><w:headerReference w:type="default" r:id="rIdHdr"/><w:footerReference w:type="default" r:id="rIdFtr"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1701" w:header="567" w:footer="567" w:gutter="0"/></w:sectPr>`,
  ].join("");
  const doc = `${XML}<w:document xmlns:w="${NS_W}" xmlns:r="${NS_R}"><w:body>${body}</w:body></w:document>`;
  const ct = `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/><Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/><Override PartName="/word/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/><Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>`;
  return zipOf({
    "[Content_Types].xml": ct,
    "_rels/.rels": rels([
      ["rId1", "officeDocument", "word/document.xml"],
      ["rId2", "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties", "docProps/core.xml"],
    ]),
    "docProps/core.xml": core("Northwind report template"),
    "word/document.xml": doc,
    "word/_rels/document.xml.rels": rels([
      ["rId1", "styles", "styles.xml"],
      ["rId2", "numbering", "numbering.xml"],
      ["rId3", "settings", "settings.xml"],
      ["rId4", "theme", "theme/theme1.xml"],
      ["rIdHdr", "header", "header1.xml"],
      ["rIdFtr", "footer", "footer1.xml"],
    ]),
    "word/styles.xml": styles,
    "word/numbering.xml": numbering,
    "word/settings.xml": `${XML}<w:settings xmlns:w="${NS_W}"><w:defaultTabStop w:val="709"/><w:characterSpacingControl w:val="doNotCompress"/></w:settings>`,
    "word/theme/theme1.xml": themeXml(CORPORATE_THEME),
    "word/header1.xml": hdr,
    "word/footer1.xml": ftr,
  });
}

// ---------------------------------------------------------------- PowerPoint

export const MIDNIGHT_THEME: ThemeInput = {
  name: "Midnight",
  major: "Georgia",
  minor: "Verdana",
  colors: { dk1: "0B1F33", lt1: "FFFFFF", dk2: "13293D", lt2: "E8EEF4", accent1: "F2A541", accent2: "3FB8AF", accent3: "E4572E", accent4: "A0C4E2", accent5: "76B041", accent6: "9B5DE5", hlink: "F2A541", folHlink: "A0C4E2" },
};

const IN = 914400;
const emu = (inches: number) => Math.round(inches * IN);
const xfrm = (x: number, y: number, w: number, h: number) => `<a:xfrm><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></a:xfrm>`;

function phShape(id: number, name: string, ph: string, box?: [number, number, number, number], text = "", lstStyle = "") {
  return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr>${ph}</p:nvPr></p:nvSpPr><p:spPr>${box ? xfrm(...box) : ""}</p:spPr><p:txBody><a:bodyPr/><a:lstStyle>${lstStyle}</a:lstStyle><a:p>${text ? `<a:r><a:rPr lang="en-US"/><a:t>${text}</a:t></a:r>` : '<a:endParaRPr lang="en-US"/>'}</a:p></p:txBody></p:sp>`;
}

const spTree = (shapes: string) =>
  `<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>${shapes}</p:spTree>`;

export async function darkPptx(): Promise<Uint8Array> {
  const W = 10;
  const H = 5.625;
  const masterShapes = [
    `<p:sp><p:nvSpPr><p:cNvPr id="2" name="Accent bar"/><p:cNvSpPr/><p:nvPr userDrawn="1"/></p:nvSpPr><p:spPr>${xfrm(0, 0, 0.18, H)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:schemeClr val="accent1"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr></p:sp>`,
    phShape(3, "Title Placeholder 1", '<p:ph type="title"/>', [0.6, 0.35, 8.8, 0.85]),
    phShape(4, "Text Placeholder 2", '<p:ph type="body" idx="1"/>', [0.6, 1.4, 8.8, 3.5]),
    phShape(5, "Footer Placeholder 3", '<p:ph type="ftr" sz="quarter" idx="11"/>', [0.6, 5.15, 6, 0.3], "", '<a:lvl1pPr><a:defRPr sz="1000"><a:solidFill><a:schemeClr val="tx2"/></a:solidFill></a:defRPr></a:lvl1pPr>'),
    phShape(6, "Slide Number Placeholder 4", '<p:ph type="sldNum" sz="quarter" idx="12"/>', [8.6, 5.15, 0.8, 0.3], "", '<a:lvl1pPr algn="r"><a:defRPr sz="1000"><a:solidFill><a:schemeClr val="tx2"/></a:solidFill></a:defRPr></a:lvl1pPr>'),
  ].join("");
  const txStyles = `<p:txStyles><p:titleStyle><a:lvl1pPr algn="l"><a:defRPr sz="3000" b="1"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mj-lt"/></a:defRPr></a:lvl1pPr></p:titleStyle><p:bodyStyle><a:lvl1pPr marL="228600" indent="-228600"><a:spcBef><a:spcPts val="600"/></a:spcBef><a:buClr><a:schemeClr val="accent1"/></a:buClr><a:buFont typeface="Arial"/><a:buChar char="–"/><a:defRPr sz="1800"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl1pPr><a:lvl2pPr marL="457200" indent="-228600"><a:buClr><a:schemeClr val="accent2"/></a:buClr><a:buChar char="•"/><a:defRPr sz="1600"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl2pPr></p:bodyStyle><p:otherStyle><a:lvl1pPr><a:defRPr sz="1800"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:defRPr></a:lvl1pPr></p:otherStyle></p:txStyles>`;
  const master = `${XML}<p:sldMaster xmlns:a="${NS_A}" xmlns:r="${NS_R}" xmlns:p="${NS_P}"><p:cSld><p:bg><p:bgPr><a:solidFill><a:schemeClr val="bg1"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>${spTree(masterShapes)}</p:cSld><p:clrMap bg1="dk1" tx1="lt1" bg2="dk2" tx2="lt2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:sldLayoutIdLst>${[1, 2, 3, 4, 5].map((n) => `<p:sldLayoutId id="${2147483648 + n}" r:id="rId${n}"/>`).join("")}</p:sldLayoutIdLst>${txStyles}</p:sldMaster>`;
  const layout = (name: string, type: string, shapes: string, bg = "") =>
    `${XML}<p:sldLayout xmlns:a="${NS_A}" xmlns:r="${NS_R}" xmlns:p="${NS_P}" type="${type}" preserve="1"><p:cSld name="${name}">${bg}${spTree(shapes)}</p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`;
  const ftr = phShape(10, "Footer Placeholder", '<p:ph type="ftr" sz="quarter" idx="11"/>');
  const num = phShape(11, "Slide Number Placeholder", '<p:ph type="sldNum" sz="quarter" idx="12"/>');
  const layouts = [
    layout(
      "Midnight Title",
      "title",
      phShape(2, "Title 1", '<p:ph type="ctrTitle"/>', [0.9, 1.6, 8.2, 1.3], "", '<a:lvl1pPr><a:defRPr sz="4000"/></a:lvl1pPr>') +
        phShape(3, "Subtitle 2", '<p:ph type="subTitle" idx="1"/>', [0.9, 3.0, 8.2, 0.8], "", '<a:lvl1pPr marL="0" indent="0"><a:buNone/><a:defRPr sz="2000"><a:solidFill><a:schemeClr val="accent2"/></a:solidFill></a:defRPr></a:lvl1pPr>'),
      `<p:bg><p:bgPr><a:solidFill><a:schemeClr val="bg2"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>`,
    ),
    layout("Midnight Content", "obj", phShape(2, "Title 1", '<p:ph type="title"/>') + phShape(3, "Content Placeholder 2", '<p:ph idx="1"/>', [0.6, 1.45, 8.8, 3.55]) + ftr + num),
    layout(
      "Midnight Section",
      "secHead",
      phShape(2, "Title 1", '<p:ph type="title"/>', [0.9, 2.0, 8.2, 1.0], "", '<a:lvl1pPr><a:defRPr sz="3600"><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></a:defRPr></a:lvl1pPr>') +
        phShape(3, "Text Placeholder 2", '<p:ph type="body" idx="1"/>', [0.9, 3.05, 8.2, 0.6], "", '<a:lvl1pPr marL="0" indent="0"><a:buNone/><a:defRPr sz="1800"/></a:lvl1pPr>') +
        num,
    ),
    layout("Midnight Two Content", "twoObj", phShape(2, "Title 1", '<p:ph type="title"/>') + phShape(3, "Content Placeholder 2", '<p:ph sz="half" idx="1"/>', [0.6, 1.45, 4.3, 3.55]) + phShape(4, "Content Placeholder 3", '<p:ph sz="half" idx="2"/>', [5.1, 1.45, 4.3, 3.55]) + ftr + num),
    layout("Midnight Blank", "blank", num),
  ];
  const slide = (shapes: string) => `${XML}<p:sld xmlns:a="${NS_A}" xmlns:r="${NS_R}" xmlns:p="${NS_P}"><p:cSld>${spTree(shapes)}</p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;
  const bulletPara = (t: string) => `<a:p><a:r><a:rPr lang="en-US"/><a:t>${t}</a:t></a:r></a:p>`;
  const slides = [
    slide(phShape(2, "Title 1", '<p:ph type="ctrTitle"/>', undefined, "Template sample title") + phShape(3, "Subtitle 2", '<p:ph type="subTitle" idx="1"/>', undefined, "Template sample subtitle")),
    slide(
      phShape(2, "Title 1", '<p:ph type="title"/>', undefined, "Where we stand today") +
        `<p:sp><p:nvSpPr><p:cNvPr id="3" name="Content 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>${["Revenue up in every region", "Two new partners signed", "Costs flat against plan"].map(bulletPara).join("")}</p:txBody></p:sp>`,
    ),
  ];
  const ctOverride = (part: string, type: string) => `<Override PartName="/${part}" ContentType="application/vnd.openxmlformats-officedocument.${type}"/>`;
  const ct = `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${[
    ctOverride("ppt/presentation.xml", "presentationml.presentation.main+xml"),
    ctOverride("ppt/slideMasters/slideMaster1.xml", "presentationml.slideMaster+xml"),
    ...layouts.map((_, i) => ctOverride(`ppt/slideLayouts/slideLayout${i + 1}.xml`, "presentationml.slideLayout+xml")),
    ...slides.map((_, i) => ctOverride(`ppt/slides/slide${i + 1}.xml`, "presentationml.slide+xml")),
    ctOverride("ppt/theme/theme1.xml", "theme+xml"),
    ctOverride("ppt/presProps.xml", "presentationml.presProps+xml"),
    ctOverride("ppt/viewProps.xml", "presentationml.viewProps+xml"),
    ctOverride("ppt/tableStyles.xml", "presentationml.tableStyles+xml"),
  ].join("")}<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>`;
  const files: Record<string, string> = {
    "[Content_Types].xml": ct,
    "_rels/.rels": rels([
      ["rId1", "officeDocument", "ppt/presentation.xml"],
      ["rId2", "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties", "docProps/core.xml"],
    ]),
    "docProps/core.xml": core("Midnight deck template"),
    "ppt/presentation.xml": `${XML}<p:presentation xmlns:a="${NS_A}" xmlns:r="${NS_R}" xmlns:p="${NS_P}" saveSubsetFonts="1"><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst><p:sldId id="256" r:id="rId2"/><p:sldId id="257" r:id="rId3"/></p:sldIdLst><p:sldSz cx="${emu(W)}" cy="${emu(H)}"/><p:notesSz cx="6858000" cy="9144000"/><p:defaultTextStyle><a:lvl1pPr><a:defRPr sz="1800"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl1pPr></p:defaultTextStyle></p:presentation>`,
    "ppt/_rels/presentation.xml.rels": rels([
      ["rId1", "slideMaster", "slideMasters/slideMaster1.xml"],
      ["rId2", "slide", "slides/slide1.xml"],
      ["rId3", "slide", "slides/slide2.xml"],
      ["rId4", "theme", "theme/theme1.xml"],
      ["rId5", "presProps", "presProps.xml"],
      ["rId6", "viewProps", "viewProps.xml"],
      ["rId7", "tableStyles", "tableStyles.xml"],
    ]),
    "ppt/slideMasters/slideMaster1.xml": master,
    "ppt/slideMasters/_rels/slideMaster1.xml.rels": rels([...layouts.map((_, i) => [`rId${i + 1}`, "slideLayout", `../slideLayouts/slideLayout${i + 1}.xml`] as [string, string, string]), ["rId9", "theme", "../theme/theme1.xml"]]),
    "ppt/theme/theme1.xml": themeXml(MIDNIGHT_THEME),
    "ppt/presProps.xml": `${XML}<p:presentationPr xmlns:a="${NS_A}" xmlns:r="${NS_R}" xmlns:p="${NS_P}"/>`,
    "ppt/viewProps.xml": `${XML}<p:viewPr xmlns:a="${NS_A}" xmlns:r="${NS_R}" xmlns:p="${NS_P}"/>`,
    "ppt/tableStyles.xml": `${XML}<a:tblStyleLst xmlns:a="${NS_A}" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>`,
  };
  layouts.forEach((xml, i) => {
    files[`ppt/slideLayouts/slideLayout${i + 1}.xml`] = xml;
    files[`ppt/slideLayouts/_rels/slideLayout${i + 1}.xml.rels`] = rels([["rId1", "slideMaster", "../slideMasters/slideMaster1.xml"]]);
  });
  slides.forEach((xml, i) => {
    files[`ppt/slides/slide${i + 1}.xml`] = xml;
    files[`ppt/slides/_rels/slide${i + 1}.xml.rels`] = rels([["rId1", "slideLayout", `../slideLayouts/slideLayout${i === 0 ? 1 : 2}.xml`]]);
  });
  return zipOf(files);
}

// ---------------------------------------------------------------- Excel

export const HARBOR_THEME: ThemeInput = {
  name: "Harbor",
  major: "Georgia",
  minor: "Verdana",
  colors: { dk1: "1B1B1B", lt1: "FFFFFF", dk2: "21413A", lt2: "EEF2EF", accent1: "2E5E4E", accent2: "D17A22", accent3: "5B8DB8", accent4: "A23B72", accent5: "8AA29E", accent6: "F1C40F", hlink: "2E5E4E", folHlink: "5B8DB8" },
};

export async function harborXlsx(): Promise<Uint8Array> {
  const styles = `${XML}<styleSheet xmlns="${NS_S}"><numFmts count="2"><numFmt numFmtId="164" formatCode="#,##0.00 &quot;EUR&quot;"/><numFmt numFmtId="165" formatCode="dd.mm.yyyy"/></numFmts><fonts count="2"><font><sz val="9"/><color theme="1"/><name val="Verdana"/><family val="2"/><scheme val="minor"/></font><font><b/><sz val="9"/><color rgb="FFFFFFFF"/><name val="Verdana"/><family val="2"/><scheme val="minor"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor theme="4"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border><left/><right/><top/><bottom style="medium"><color theme="5"/></bottom><diagonal/></border></borders><cellStyleXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="1" applyFont="1" applyFill="1" applyBorder="1"/></cellStyleXfs><cellXfs count="4"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="1" applyFont="1" applyFill="1" applyBorder="1"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs><cellStyles count="2"><cellStyle name="Normal" xfId="0" builtinId="0"/><cellStyle name="Harbor Header" xfId="1"/></cellStyles><dxfs count="0"/><tableStyles count="0" defaultTableStyle="TableStyleMedium7" defaultPivotStyle="PivotStyleLight16"/></styleSheet>`;
  const strings = ["Vessel", "Arrival", "Port fee", "Northern Star", "Blue Heron", "Total fees are charged in euro and invoiced at the end of each month."];
  const sst = `${XML}<sst xmlns="${NS_S}" count="${strings.length}" uniqueCount="${strings.length}">${strings.map((s) => `<si><t>${s}</t></si>`).join("")}</sst>`;
  const sheet = `${XML}<worksheet xmlns="${NS_S}" xmlns:r="${NS_R}"><dimension ref="A1:C5"/><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="12"/><cols><col min="1" max="1" width="22" customWidth="1"/><col min="2" max="2" width="12" customWidth="1"/><col min="3" max="3" width="16" customWidth="1"/></cols><sheetData><row r="1"><c r="A1" s="1" t="s"><v>0</v></c><c r="B1" s="1" t="s"><v>1</v></c><c r="C1" s="1" t="s"><v>2</v></c></row><row r="2"><c r="A2" t="s"><v>3</v></c><c r="B2" s="3"><v>46100</v></c><c r="C2" s="2"><v>1250.5</v></c></row><row r="3"><c r="A3" t="s"><v>4</v></c><c r="B3" s="3"><v>46104</v></c><c r="C3" s="2"><v>980</v></c></row><row r="5"><c r="A5" t="s"><v>5</v></c></row></sheetData><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/><tableParts count="1"><tablePart r:id="rId1"/></tableParts></worksheet>`;
  const table = `${XML}<table xmlns="${NS_S}" id="1" name="Fees" displayName="Fees" ref="A1:C3" totalsRowShown="0"><autoFilter ref="A1:C3"/><tableColumns count="3"><tableColumn id="1" name="Vessel"/><tableColumn id="2" name="Arrival"/><tableColumn id="3" name="Port fee"/></tableColumns><tableStyleInfo name="TableStyleMedium7" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>`;
  const ct = `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/><Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>`;
  return zipOf({
    "[Content_Types].xml": ct,
    "_rels/.rels": rels([
      ["rId1", "officeDocument", "xl/workbook.xml"],
      ["rId2", "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties", "docProps/core.xml"],
    ]),
    "docProps/core.xml": core("Harbor fees template"),
    "xl/workbook.xml": `${XML}<workbook xmlns="${NS_S}" xmlns:r="${NS_R}"><sheets><sheet name="Fees" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    "xl/_rels/workbook.xml.rels": rels([
      ["rId1", "worksheet", "worksheets/sheet1.xml"],
      ["rId2", "theme", "theme/theme1.xml"],
      ["rId3", "styles", "styles.xml"],
      ["rId4", "sharedStrings", "sharedStrings.xml"],
    ]),
    "xl/worksheets/sheet1.xml": sheet,
    "xl/worksheets/_rels/sheet1.xml.rels": rels([["rId1", "table", "../tables/table1.xml"]]),
    "xl/tables/table1.xml": table,
    "xl/theme/theme1.xml": themeXml(HARBOR_THEME),
    "xl/styles.xml": styles,
    "xl/sharedStrings.xml": sst,
  });
}

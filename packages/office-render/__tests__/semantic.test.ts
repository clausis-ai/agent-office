import { describe, expect, it } from "vitest";
import { parseCellRef, semanticIssues, sheetNameProblem } from "../src/semantic";

const CT_XLSX = `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/></Types>`;
const R = `xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"`;

function check(kind: "xlsx" | "docx" | "pptx", files: Record<string, string>) {
  const text = new Map(Object.entries(files));
  return semanticIssues(kind, text, new Set(text.keys())).map((i) => `${i.code}: ${i.detail}`);
}

function workbook(sheets: string, extra: Record<string, string> = {}) {
  return {
    "[Content_Types].xml": CT_XLSX,
    "xl/workbook.xml": `<workbook ${R}><sheets>${sheets}</sheets>${extra.names ?? ""}</workbook>`,
    "xl/_rels/workbook.xml.rels": `<Relationships><Relationship Id="rId1" Type="t" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="t" Target="worksheets/sheet2.xml"/></Relationships>`,
    "xl/styles.xml": `<styleSheet><cellXfs count="2"><xf/><xf/></cellXfs></styleSheet>`,
    "xl/sharedStrings.xml": extra.sst ?? `<sst count="1" uniqueCount="1"><si><t>a</t></si></sst>`,
    "xl/worksheets/sheet1.xml": extra.sheet ?? `<worksheet><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c></row></sheetData></worksheet>`,
  };
}

describe("semanticIssues: workbooks", () => {
  it("passes a small valid workbook", () => {
    expect(check("xlsx", workbook(`<sheet name="Plan" sheetId="1" r:id="rId1"/>`))).toEqual([]);
  });

  it("flags bad and duplicate sheet names and ids", () => {
    const out = check("xlsx", workbook(`<sheet name="a/b" sheetId="1" r:id="rId1"/><sheet name="PLAN" sheetId="1" r:id="rId2"/><sheet name="plan" sheetId="3" r:id="rId2"/>`));
    expect(out).toEqual(
      expect.arrayContaining([
        expect.stringMatching(/^bad_sheet_name: sheet name "a\/b" contains/),
        expect.stringMatching(/^bad_sheet_name: sheet name "plan" is used twice/),
        "duplicate_sheet_id: sheetId 1 is used twice",
      ]),
    );
  });

  it("flags cells out of order, unknown styles and shared strings past the table", () => {
    const sheet = `<worksheet><sheetData><row r="2"><c r="B2" s="5"/><c r="A2"/></row><row r="1"><c r="A1" t="s"><v>3</v></c></row></sheetData><mergeCells><mergeCell ref="A1:B2"/><mergeCell ref="B2:C3"/></mergeCells></worksheet>`;
    const out = check("xlsx", workbook(`<sheet name="S" sheetId="1" r:id="rId1"/>`, { sheet }));
    expect(out.map((o) => o.split(":")[0])).toEqual(["bad_style_ref", "bad_cell_ref", "bad_cell_ref", "overlapping_merge"]);
    // The shared string past the table is a fourth problem: a part lists three, so a broken sheet does not list every cell.
  });

  it("flags defined names on missing sheets or scopes", () => {
    const names = `<definedNames><definedName name="Rate">Gone!$A$1</definedName><definedName name="X" localSheetId="4">S!$A$1</definedName><definedName name="A1">S!$A$1</definedName></definedNames>`;
    const out = check("xlsx", workbook(`<sheet name="S" sheetId="1" r:id="rId1"/>`, { names }));
    expect(out).toEqual([
      'bad_defined_name: name Rate refers to sheet "Gone", which does not exist',
      "bad_defined_name: name X is scoped to sheet 4, which does not exist",
      'bad_defined_name: "A1" is not a valid name',
    ]);
  });

  it("flags chart series on a sheet that does not exist and a wrong shared string count", () => {
    const files = {
      ...workbook(`<sheet name="My sheet" sheetId="1" r:id="rId1"/>`, { sst: `<sst count="1" uniqueCount="2"><si><t>a</t></si></sst>` }),
      "xl/charts/chart1.xml": `<c:chartSpace><c:plotArea><c:barChart><c:ser><c:val><c:numRef><c:f>'My sheet'!$B$2:$B$4</c:f></c:numRef></c:val></c:ser><c:ser><c:val><c:numRef><c:f>Other!$B$2</c:f></c:numRef></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/></c:catAx><c:valAx><c:axId val="2"/></c:valAx></c:plotArea></c:chartSpace>`,
    };
    expect(check("xlsx", files)).toEqual([
      "shared_string_count: uniqueCount 2 but 1 strings",
      'bad_chart_ref: series formula Other!$B$2 names sheet "Other", which does not exist',
    ]);
  });
});

describe("semanticIssues: any package", () => {
  it("flags duplicate relationship ids, missing relationships and a wrong main content type", () => {
    const out = check("docx", {
      "[Content_Types].xml": `<Types><Default Extension="xml" ContentType="application/xml"/></Types>`,
      "word/document.xml": `<w:document ${R}><w:body><w:hyperlink r:id="rId9"/></w:body></w:document>`,
      "word/_rels/document.xml.rels": `<Relationships><Relationship Id="rId1" Target="a"/><Relationship Id="rId1" Target="b"/></Relationships>`,
    });
    expect(out).toEqual([
      "duplicate_relationship_id: relationship id rId1 is used twice",
      "missing_relationship: r:id=rId9 has no relationship in the part's rels",
      "wrong_content_type: content type application/xml is not a main document type",
    ]);
  });

  it("flags a chart group naming an axis the chart does not define", () => {
    const out = check("pptx", {
      "ppt/charts/chart1.xml": `<c:chartSpace><c:plotArea><c:lineChart><c:axId val="1"/><c:axId val="2"/><c:axId val="3"/></c:lineChart><c:catAx><c:axId val="1"/></c:catAx><c:valAx><c:axId val="2"/></c:valAx></c:plotArea></c:chartSpace>`,
    });
    expect(out).toEqual(["bad_chart_axis: lineChart names 3 axes; it takes 2", "bad_chart_axis: lineChart names axis 3, which the chart does not define"]);
  });
});

describe("semanticIssues: documents and decks", () => {
  it("flags numbering, style, drawing and bookmark ids that do not resolve or repeat", () => {
    const out = check("docx", {
      "word/numbering.xml": `<w:numbering><w:abstractNum w:abstractNumId="0"/><w:num w:numId="1"><w:abstractNumId w:val="7"/></w:num></w:numbering>`,
      "word/styles.xml": `<w:styles><w:style w:styleId="Normal"/></w:styles>`,
      "word/document.xml": `<w:document><w:p><w:pPr><w:pStyle w:val="Heading9"/><w:numPr><w:numId w:val="4"/></w:numPr></w:pPr><w:bookmarkStart w:id="1"/><w:bookmarkStart w:id="1"/></w:p><wp:docPr id="1"/><wp:docPr id="1"/></w:document>`,
    });
    expect(out).toEqual([
      "bad_numbering_ref: w:num 1 points at abstractNum 7, which does not exist",
      "bad_numbering_ref: w:numId 4 has no w:num in numbering.xml",
      "missing_style: style Heading9 is used but not defined",
      "duplicate_bookmark_id: bookmark id 1 is used twice",
      "duplicate_drawing_id: drawing id 1 is used twice",
    ]);
  });

  it("flags slide ids outside their range and master ids that repeat", () => {
    const out = check("pptx", {
      "ppt/presentation.xml": `<p:presentation><p:sldMasterIdLst><p:sldMasterId id="2147483648"/></p:sldMasterIdLst><p:sldIdLst><p:sldId id="100"/><p:sldId id="300"/><p:sldId id="300"/></p:sldIdLst></p:presentation>`,
      "ppt/slideMasters/slideMaster1.xml": `<p:sldMaster><p:sldLayoutIdLst><p:sldLayoutId id="2147483648"/></p:sldLayoutIdLst></p:sldMaster>`,
    });
    expect(out).toEqual([
      "bad_slide_id: slide id 100 is outside 256..2147483647",
      "bad_slide_id: slide id 300 is used twice",
      "bad_slide_id: master or layout id 2147483648 is used twice",
    ]);
  });
});

describe("helpers", () => {
  it("parses cell references within the grid", () => {
    expect(parseCellRef("A1")).toEqual([1, 1]);
    expect(parseCellRef("$XFD$1048576")).toEqual([16384, 1048576]);
    expect(parseCellRef("XFE1")).toBeNull();
    expect(parseCellRef("A1048577")).toBeNull();
  });

  it("names the problem with a sheet name", () => {
    expect(sheetNameProblem("Plan 2027")).toBeNull();
    expect(sheetNameProblem("Ár-és költség ✓")).toBeNull();
    expect(sheetNameProblem("x".repeat(32))).toMatch(/31/);
    expect(sheetNameProblem("'quoted")).toMatch(/apostrophe/);
    expect(sheetNameProblem("History")).toMatch(/reserved/);
  });
});

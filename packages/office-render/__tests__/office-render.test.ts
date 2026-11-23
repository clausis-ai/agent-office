import { execFileSync } from "node:child_process";
import { existsSync, mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import {
  findOfficeTools,
  normalizeLocale,
  profileXcu,
  recalcWorkbook,
  renderToPngs,
  scanWorkbook,
  validatePackage,
} from "../src";
import { brokenWorkbook, toBytes } from "./fixtures";

const PNG_MAGIC = [0x89, 0x50, 0x4e, 0x47];
const tools = findOfficeTools();
const PDFTOTEXT = ["/opt/homebrew/bin/pdftotext", "/usr/bin/pdftotext"].find((p) => existsSync(p));

function pdfText(pdf: Uint8Array): string {
  const dir = mkdtempSync(join(tmpdir(), "office-render-test-"));
  try {
    writeFileSync(join(dir, "f.pdf"), pdf);
    return execFileSync(PDFTOTEXT!, ["-layout", join(dir, "f.pdf"), "-"], { encoding: "utf8" });
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
}

describe("profile + locale", () => {
  it("normalizes app locales to LibreOffice tags", () => {
    expect(normalizeLocale("hu")).toBe("hu-HU");
    expect(normalizeLocale("cs")).toBe("cs-CZ");
    expect(normalizeLocale("sl")).toBe("sl-SI");
    expect(normalizeLocale("de_AT")).toBe("de-AT");
    expect(normalizeLocale(undefined)).toBe("en-US");
  });

  it("forces recalculation and sets the locale", () => {
    const xcu = profileXcu("hu-HU");
    expect(xcu).toContain('oor:name="OOXMLRecalcMode" oor:op="fuse"><value>0</value>');
    expect(xcu).toContain('oor:name="ODFRecalcMode" oor:op="fuse"><value>0</value>');
    expect(xcu).toContain("<value>hu-HU</value>");
  });
});

describe("scanWorkbook (no LibreOffice)", () => {
  it("counts formulas and stale cached values, maps sheet names", async () => {
    const scan = await scanWorkbook(await toBytes(await brokenWorkbook()));
    expect(scan.formulaCount).toBe(5);
    expect(scan.cachedCount).toBe(5);
    // Cached 0s are not errors yet: that is exactly why a forced recalc is needed.
    expect(scan.errors).toEqual([]);
  });

  it("reads error cells with prefixed namespaces (ClosedXML style)", async () => {
    const zip = await brokenWorkbook();
    zip.file(
      "xl/worksheets/sheet2.xml",
      `<x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:sheetData><x:row r="1"><x:c r="C7" t="e"><x:f>1/0</x:f><x:v>#DIV/0!</x:v></x:c><x:c r="D7"/></x:row></x:sheetData></x:worksheet>`,
    );
    const scan = await scanWorkbook(await toBytes(zip));
    expect(scan.errors).toEqual([{ sheet: "Összesítő", ref: "C7", error: "#DIV/0!", formula: "1/0" }]);
  });
});

describe("validatePackage (no LibreOffice)", () => {
  it("passes a clean workbook", async () => {
    const report = await validatePackage(await toBytes(await brokenWorkbook()), "xlsx");
    expect(report).toEqual({ ok: true, kind: "xlsx", issues: [] });
  });

  it("finds broken XML, dangling rels, uncovered parts and stale overrides", async () => {
    const zip = await brokenWorkbook();
    zip.file("xl/worksheets/sheet1.xml", "<worksheet><sheetData></worksheet>");
    zip.file(
      "xl/_rels/workbook.xml.rels",
      (await zip.file("xl/_rels/workbook.xml.rels")!.async("string")).replace("styles.xml", "nope.xml"),
    );
    zip.file("xl/media/logo.png", new Uint8Array([1, 2, 3]));
    zip.remove("xl/styles.xml");
    const report = await validatePackage(await toBytes(zip), "xlsx");
    expect(report.ok).toBe(false);
    const codes = report.issues.map((i) => `${i.code}:${i.part}`).sort();
    expect(codes).toEqual([
      "bad_xml:xl/worksheets/sheet1.xml",
      "broken_relationship:xl/_rels/workbook.xml.rels",
      "stale_content_type_override:xl/styles.xml",
      "uncovered_part:xl/media/logo.png",
    ]);
  });

  it("rejects non-zip bytes and the wrong kind", async () => {
    const junk = await validatePackage(new TextEncoder().encode("not a zip"));
    expect(junk.issues[0].code).toBe("zip_unreadable");
    const wrong = await validatePackage(await toBytes(await brokenWorkbook()), "pptx");
    expect(wrong.ok).toBe(false);
    expect(wrong.issues[0]).toMatchObject({ code: "missing_main_part", part: "ppt/presentation.xml" });
  });

  it("flags characters XML forbids, raw or as references", async () => {
    for (const [text, want] of [["a\u0000b", "U+0000"], ["a&#x1F;b", "&#x1F;"], ["&#65535;", "&#65535;"]] as const) {
      const zip = new JSZip();
      zip.file("[Content_Types].xml", `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>`);
      zip.file("word/document.xml", `<w:document xmlns:w="w"><w:t>${text}</w:t></w:document>`);
      const report = await validatePackage(await toBytes(zip));
      expect(report.issues.find((i) => i.code === "bad_xml")?.detail).toContain(want);
    }
    const zip = new JSZip();
    zip.file("word/document.xml", `<w:document xmlns:w="w"><w:t>&#55295; &#57344; &#x9; 日本 🙂</w:t></w:document>`);
    expect((await validatePackage(await toBytes(zip))).issues.filter((i) => i.code === "bad_xml")).toEqual([]);
  });

  it("flags duplicate shape ids on a slide", async () => {
    const zip = new JSZip();
    zip.file(
      "[Content_Types].xml",
      `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/></Types>`,
    );
    zip.file("ppt/presentation.xml", "<p:presentation xmlns:p='p'/>");
    zip.file(
      "ppt/slides/slide1.xml",
      `<p:sld xmlns:p="p"><p:cNvPr id="1" name="g"/><p:cNvPr id="1" name="title"/><p:cNvPr id="2" name="body"/></p:sld>`,
    );
    const report = await validatePackage(await toBytes(zip), "pptx");
    expect(report.issues).toEqual([
      { code: "duplicate_shape_id", severity: "error", part: "ppt/slides/slide1.xml", detail: "duplicate cNvPr id 1" },
    ]);
  });
});

describe.skipIf(!tools)("with LibreOffice", () => {
  it("recalcWorkbook ignores stale cached values and lists every formula error", async () => {
    const res = await recalcWorkbook(await toBytes(await brokenWorkbook()), { locale: "hu" });
    expect(res.formulaCount).toBeGreaterThanOrEqual(4);
    expect(res.cachedCount).toBe(res.formulaCount);
    const byRef = Object.fromEntries(res.errors.map((e) => [e.ref, e]));
    expect(byRef.B3).toMatchObject({ sheet: "Összesítő", error: "#DIV/0!" });
    expect(byRef.B4?.error).toBe("#NAME?");
    expect(byRef.B5?.error).toMatch(/^#(REF!|NAME\?)$/);
    expect(byRef.B1).toBeUndefined();
    expect(byRef.B2).toBeUndefined();
    const sheet2 = await (await JSZip.loadAsync(res.bytes)).file("xl/worksheets/sheet2.xml")!.async("string");
    expect(sheet2).toMatch(/<c r="B1"[^>]*>.*?<v>31937500<\/v>/s);
    expect(sheet2).toMatch(/<c r="B2"[^>]*>.*?<v>20<\/v>/s);
    expect((await validatePackage(res.bytes, "xlsx")).ok).toBe(true);
  }, 60_000);

  it("renderToPngs renders recalculated values in the file's locale", async () => {
    const bytes = await toBytes(await brokenWorkbook());
    const hu = await renderToPngs(bytes, "xlsx", { locale: "hu", dpi: 40 });
    expect(hu.pages.length).toBeGreaterThanOrEqual(1);
    for (const p of hu.pages) expect([...p.slice(0, 4)]).toEqual(PNG_MAGIC);
    if (PDFTOTEXT) {
      // Hungarian grouping uses a (no-break) space; en-US uses commas. Stale cache would print 0 Ft.
      expect(pdfText(hu.pdf)).toMatch(/31\s937\s500 Ft/u);
      const en = await renderToPngs(bytes, "xlsx", { locale: "en-US", dpi: 40 });
      expect(pdfText(en.pdf)).toContain("31,937,500 Ft");
    }
  }, 90_000);
});

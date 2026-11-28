import { EXAMPLE_DECK_SPEC, EXAMPLE_DOCUMENT_SPEC, EXAMPLE_WORKBOOK_SPEC } from "@vatsonai/office-spec";
import { validatePackage } from "@vatsonai/office-render";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { corporateDocx, darkPptx, harborXlsx } from "../../office-style/__tests__/fixtures/templates";
import { buildDeck, buildDocument, buildWorkbook, DIGITAL_SOURCE_TYPE, type Provenance } from "../src";

// No generated file may say it was made by a program or a model: not in the
// document properties, speaker notes, comments, or the workbooks embedded
// behind charts. CSV output has no metadata, so there is nothing to scan.

const BANNED: readonly RegExp[] = [
  /generat/i,
  /\bAI\b/,
  /artificial/i,
  /pptxgen/i,
  /xlsxwriter/i,
  /docx\.js/i,
  /jszip/i,
  /ironcalc/i,
  /libreoffice|openoffice|soffice/i,
  /claude|anthropic|\bGPT|openai|gemini|mistral|llama|deepseek/i,
  // Our own names, built from parts so the repository name check does not match this file.
  new RegExp(["vat" + "son", "clau" + "sis", "eve-office"].join("|"), "i"),
  /un-named/i,
  // Vendor and program names: Office's own namespaces and part names are stripped first (`officeConventions`).
  /microsoft|excel|powerpoint/i,
  /<Application>|<AppVersion>/,
];
/**
 * What Office itself writes in every file: namespace and relationship-type
 * URIs (schemas.microsoft.com, urn:schemas-microsoft-com), the default
 * theme's script fonts ("Microsoft Yi Baiti") and the embedded chart
 * workbook's part name, which is the name PowerPoint gives it.
 */
const officeConventions = (xml: string) =>
  xml
    .replace(/"(?:https?:\/\/|urn:)[^"]*"/g, '""')
    .replace(/\btypeface="[^"]*"/g, "")
    .replace(/Microsoft_Excel_Worksheet\d*\.xlsx/g, "");
const AUTHOR_FIELDS = /<(dc:creator|cp:lastModifiedBy)>([^<]*)<\/\1>/g;

/** Every text part of a package, including packages embedded in it. */
async function textParts(bytes: Uint8Array, prefix = ""): Promise<Array<[string, string]>> {
  const zip = await JSZip.loadAsync(bytes);
  const out: Array<[string, string]> = [];
  for (const name of Object.keys(zip.files)) {
    if (zip.files[name].dir) continue;
    const file = zip.file(name)!;
    if (/\.(xlsx|pptx|docx)$/.test(name)) out.push(...(await textParts(await file.async("uint8array"), `${prefix}${name}!`)));
    else if (/\.(xml|rels|vml)$/.test(name)) out.push([`${prefix}${name}`, await file.async("string")]);
  }
  return out;
}

const samples = {
  xlsx: async () => {
    const r = await buildWorkbook(EXAMPLE_WORKBOOK_SPEC, { recalc: "never" });
    if (!r.ok) throw new Error(r.feedback);
    return r.bytes;
  },
  pptx: async () => {
    const r = await buildDeck(EXAMPLE_DECK_SPEC, { render: "never" });
    if (!r.ok) throw new Error(r.feedback);
    return r.bytes;
  },
  docx: async () => {
    const r = await buildDocument(EXAMPLE_DOCUMENT_SPEC);
    if (!r.ok) throw new Error(r.feedback);
    return r.bytes;
  },
  // A deck without a company: the slide library's own name must not fill the gap.
  "pptx without company": async () => {
    const { company: _company, ...spec } = EXAMPLE_DECK_SPEC as typeof EXAMPLE_DECK_SPEC & { company?: string };
    const r = await buildDeck(spec, { render: "never" });
    if (!r.ok) throw new Error(r.feedback);
    return r.bytes;
  },
  "xlsx with a template": async () => {
    const r = await buildWorkbook(EXAMPLE_WORKBOOK_SPEC, { recalc: "never", template: await harborXlsx() });
    if (!r.ok) throw new Error(r.feedback);
    return r.bytes;
  },
  "pptx with a template": async () => {
    const r = await buildDeck(EXAMPLE_DECK_SPEC, { render: "never", template: await darkPptx() });
    if (!r.ok) throw new Error(r.feedback);
    return r.bytes;
  },
  "docx with a template": async () => {
    const r = await buildDocument(EXAMPLE_DOCUMENT_SPEC, { template: await corporateDocx() });
    if (!r.ok) throw new Error(r.feedback);
    return r.bytes;
  },
};

describe("no made-by-a-program line in generated files", () => {
  for (const [kind, build] of Object.entries(samples)) {
    it(`${kind}: no tool or model name, author fields empty`, async () => {
      const parts = await textParts(await build());
      expect(parts.length).toBeGreaterThan(3);
      const hits: string[] = [];
      for (const [name, text] of parts) {
        const scanned = officeConventions(text);
        for (const re of BANNED) {
          const m = re.exec(scanned);
          if (m) hits.push(`${name}: ${scanned.slice(Math.max(0, m.index - 30), m.index + 30)}`);
        }
        for (const m of text.matchAll(AUTHOR_FIELDS)) {
          if (m[2]!.trim()) hits.push(`${name}: ${m[1]} = ${m[2]}`);
        }
      }
      expect(hits).toEqual([]);
    });
  }

  it("scans the parts that carry notes, comments and chart workbooks", async () => {
    const deck = (await textParts(await samples.pptx())).map(([n]) => n);
    expect(deck.some((n) => n.startsWith("ppt/notesSlides/"))).toBe(true);
    expect(deck.some((n) => /^ppt\/embeddings\/[^!]+\.xlsx!docProps\/core\.xml$/.test(n))).toBe(true);
    const book = (await textParts(await samples.xlsx())).map(([n]) => n);
    expect(book.some((n) => /^xl\/comments\d*\.xml$/.test(n))).toBe(true);
    const doc = (await textParts(await samples.docx())).map(([n]) => n);
    expect(doc).toEqual(expect.arrayContaining(["docProps/core.xml", "docProps/app.xml"]));
  });
});

describe("opt-in provenance", () => {
  const date = new Date("2026-11-22T10:30:00.000Z");
  const built = {
    xlsx: async (provenance?: Provenance) => {
      const r = await buildWorkbook(EXAMPLE_WORKBOOK_SPEC, { recalc: "never", provenance });
      if (!r.ok) throw new Error(r.feedback);
      return r.bytes;
    },
    pptx: async (provenance?: Provenance) => {
      const r = await buildDeck(EXAMPLE_DECK_SPEC, { render: "never", provenance });
      if (!r.ok) throw new Error(r.feedback);
      return r.bytes;
    },
    docx: async (provenance?: Provenance) => {
      const r = await buildDocument(EXAMPLE_DOCUMENT_SPEC, { provenance });
      if (!r.ok) throw new Error(r.feedback);
      return r.bytes;
    },
  } as const;
  const PROPERTY = /<property fmtid="\{D5CDD505-2E9C-101B-9397-08002B2CF9AE\}" pid="(\d+)" name="([^"]+)"><vt:(\w+)>([^<]*)<\/vt:\3><\/property>/g;

  for (const [kind, build] of Object.entries(built) as Array<[keyof typeof built, (p?: Provenance) => Promise<Uint8Array>]>) {
    it(`${kind}: off by default, no provenance property anywhere`, async () => {
      const parts = await textParts(await build());
      const custom = parts.find(([n]) => n === "docProps/custom.xml")?.[1] ?? "";
      expect(custom).not.toMatch(/<property\b/);
      expect(parts.filter(([, t]) => /AIGenerat|DigitalSourceType|trainedAlgorithmicMedia/.test(t)).map(([n]) => n)).toEqual([]);
    });

    it(`${kind}: on, writes exactly the documented custom properties and nothing in the body`, async () => {
      const bytes = await build({ generator: "Example Assistant 1.0", date });
      expect((await validatePackage(bytes, kind)).issues).toEqual([]);
      const parts = await textParts(bytes);
      const custom = parts.find(([n]) => n === "docProps/custom.xml")?.[1] ?? "";
      expect([...custom.matchAll(PROPERTY)].map((m) => [m[1], m[2], m[3], m[4]])).toEqual([
        ["2", "AIGenerated", "bool", "true"],
        ["3", "AIGenerator", "lpwstr", "Example Assistant 1.0"],
        ["4", "AIGeneratedAt", "filetime", "2026-11-22T10:30:00Z"],
        ["5", "DigitalSourceType", "lpwstr", DIGITAL_SOURCE_TYPE],
      ]);
      expect(custom.match(/<property\b/g)).toHaveLength(4);
      const ct = parts.find(([n]) => n === "[Content_Types].xml")![1];
      expect(ct.match(/PartName="\/docProps\/custom\.xml"/g)).toHaveLength(1);
      const rels = parts.find(([n]) => n === "_rels/.rels")![1];
      expect(rels.match(/relationships\/custom-properties"/g)).toHaveLength(1);
      const elsewhere = parts.filter(([n, t]) => n !== "docProps/custom.xml" && /AIGenerat|trainedAlgorithmicMedia/.test(t)).map(([n]) => n);
      expect(elsewhere).toEqual([]);
    });
  }

  it("true writes the properties without a generator, dated now", async () => {
    const parts = await textParts(await built.docx(true));
    const custom = parts.find(([n]) => n === "docProps/custom.xml")![1];
    expect([...custom.matchAll(PROPERTY)].map((m) => m[2])).toEqual(["AIGenerated", "AIGeneratedAt", "DigitalSourceType"]);
    const at = /name="AIGeneratedAt"><vt:filetime>([^<]+)</.exec(custom)![1];
    expect(Math.abs(Date.parse(at) - Date.now())).toBeLessThan(60_000);
  });

  it("deck author and company come only from the spec", async () => {
    const r = await buildDeck({ ...EXAMPLE_DECK_SPEC, author: "Jane Doe" }, { render: "never" });
    if (!r.ok) throw new Error(r.feedback);
    const parts = await textParts(r.bytes);
    expect(parts.find(([n]) => n === "docProps/core.xml")![1]).toContain("<dc:creator>Jane Doe</dc:creator>");
    expect(parts.find(([n]) => n === "docProps/app.xml")![1]).toContain(`<Company>${EXAMPLE_DECK_SPEC.company}</Company>`);
  });
});

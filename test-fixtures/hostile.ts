import { deflateRawSync } from "node:zlib";

// Hostile inputs for the readers (office-read, preview, validatePackage),
// generated in code so no binary fixture is committed: damaged zips, zip
// bombs, XML with external and recursive entities, huge and deeply nested
// XML, encrypted and legacy binary files, macro-enabled packages, Strict OOXML
// and OpenDocument files. Each is small on disk; the bombs are small until
// something inflates them. Not published.

export interface ZipEntry {
  name: string;
  data: Uint8Array | string;
  /** Store (0) or deflate (8, default). */
  method?: 0 | 8;
  /** Uncompressed size to write in the headers instead of the real one (a header that lies). */
  declaredSize?: number;
  /** Set the encryption flag. */
  encrypted?: boolean;
  /** Damage the stored bytes after the checksum was taken. */
  corrupt?: boolean;
}

const CRC_TABLE = Array.from({ length: 256 }, (_, n) => {
  let c = n;
  for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
  return c >>> 0;
});

function crc32(data: Uint8Array): number {
  let c = 0xffffffff;
  for (const b of data) c = CRC_TABLE[(c ^ b) & 0xff]! ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}

/** A zip archive written by hand, so headers can say what a test wants them to. */
export function zip(entries: readonly ZipEntry[]): Uint8Array {
  const enc = new TextEncoder();
  const locals: Buffer[] = [];
  const centrals: Buffer[] = [];
  let offset = 0;
  for (const e of entries) {
    const raw = typeof e.data === "string" ? enc.encode(e.data) : e.data;
    const method = e.method ?? 8;
    const body = method === 8 ? deflateRawSync(raw) : Buffer.from(raw);
    if (e.corrupt) for (let i = Math.floor(body.length / 3); i < Math.min(body.length, Math.floor(body.length / 3) + 8); i++) body[i] = body[i]! ^ 0x5a;
    const name = Buffer.from(e.name, "utf8");
    const size = e.declaredSize ?? raw.length;
    const flags = (e.encrypted ? 1 : 0) | 0x800;
    const crc = crc32(raw);
    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(20, 4);
    local.writeUInt16LE(flags, 6);
    local.writeUInt16LE(method, 8);
    local.writeUInt32LE(crc, 14);
    local.writeUInt32LE(body.length, 18);
    local.writeUInt32LE(size, 22);
    local.writeUInt16LE(name.length, 26);
    locals.push(local, name, body);
    const central = Buffer.alloc(46);
    central.writeUInt32LE(0x02014b50, 0);
    central.writeUInt16LE(20, 4);
    central.writeUInt16LE(20, 6);
    central.writeUInt16LE(flags, 8);
    central.writeUInt16LE(method, 10);
    central.writeUInt32LE(crc, 16);
    central.writeUInt32LE(body.length, 20);
    central.writeUInt32LE(size, 24);
    central.writeUInt16LE(name.length, 28);
    central.writeUInt32LE(offset, 42);
    centrals.push(central, name);
    offset += 30 + name.length + body.length;
  }
  const dir = Buffer.concat(centrals);
  const end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0);
  end.writeUInt16LE(entries.length, 8);
  end.writeUInt16LE(entries.length, 10);
  end.writeUInt32LE(dir.length, 12);
  end.writeUInt32LE(offset, 16);
  return new Uint8Array(Buffer.concat([...locals, dir, end]));
}

const CT = (overrides: string) =>
  `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${overrides}</Types>`;
const ROOT_RELS = (target: string) =>
  `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="${target}"/></Relationships>`;
const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

/** A one-paragraph .docx whose document part is `body` (the inside of <w:body>), optionally after a prolog. */
export function docx(body: string, prolog = ""): Uint8Array {
  return zip([
    { name: "[Content_Types].xml", data: CT('<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>') },
    { name: "_rels/.rels", data: ROOT_RELS("word/document.xml") },
    { name: "word/document.xml", data: `<?xml version="1.0" encoding="UTF-8"?>${prolog}<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>` },
  ]);
}

/** Like `docx`, with options for the document part's zip entry. */
function docxParts(body: string, entry: Partial<ZipEntry>): Uint8Array {
  return zip([
    { name: "[Content_Types].xml", data: CT('<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>') },
    { name: "_rels/.rels", data: ROOT_RELS("word/document.xml") },
    { name: "word/document.xml", data: `<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`, ...entry },
  ]);
}

const para = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;

/** A one-sheet .xlsx whose sheet data is `rows`, with an optional shared string table. */
export function xlsx(rows: string, sharedStrings?: string, opts: { macro?: boolean; strict?: boolean } = {}): Uint8Array {
  const ns = opts.strict ? "http://purl.oclc.org/ooxml/spreadsheetml/main" : "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  const rel = opts.strict ? "http://purl.oclc.org/ooxml/officeDocument/relationships" : "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const main = opts.macro ? "application/vnd.ms-excel.sheet.macroEnabled.main+xml" : "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";
  return zip([
    { name: "[Content_Types].xml", data: CT(`<Override PartName="/xl/workbook.xml" ContentType="${main}"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>${sharedStrings ? '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>' : ""}${opts.macro ? '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>' : ""}`) },
    { name: "_rels/.rels", data: ROOT_RELS("xl/workbook.xml") },
    { name: "xl/workbook.xml", data: `<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="${ns}" xmlns:r="${rel}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>` },
    { name: "xl/_rels/workbook.xml.rels", data: `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/worksheet" Target="worksheets/sheet1.xml"/>${sharedStrings ? `<Relationship Id="rId2" Type="${rel}/sharedStrings" Target="sharedStrings.xml"/>` : ""}${opts.macro ? `<Relationship Id="rId3" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>` : ""}</Relationships>` },
    { name: "xl/worksheets/sheet1.xml", data: `<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="${ns}"><sheetData>${rows}</sheetData></worksheet>` },
    ...(sharedStrings ? [{ name: "xl/sharedStrings.xml", data: sharedStrings }] : []),
    ...(opts.macro ? [{ name: "xl/vbaProject.bin", data: new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 1, 2, 3]), method: 0 as const }] : []),
  ]);
}

/** A compound file (OLE) header: what an encrypted .docx/.xlsx/.pptx or a legacy .doc is on disk. */
export function compoundFile(streamName = "EncryptionInfo"): Uint8Array {
  const out = new Uint8Array(1536);
  out.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
  const name = new TextEncoder().encode(streamName.split("").join("\0"));
  out.set(name, 1024);
  return out;
}

/** Every hostile case: a name, the bytes, and what a reader must do with them. */
export function hostileCases(): { name: string; bytes: Uint8Array; expect: "error" | "read" }[] {
  const good = docx(para("Hello"));
  const zeros = new Uint8Array(200 * 1024 * 1024);
  const deep = "<w:p>".repeat(100_000) + "</w:p>".repeat(100_000);
  const laughs = `<!DOCTYPE lolz [<!ENTITY lol "lol"><!ENTITY lol1 "&lol;&lol;&lol;&lol;&lol;&lol;&lol;&lol;&lol;&lol;"><!ENTITY lol2 "&lol1;&lol1;&lol1;&lol1;&lol1;&lol1;&lol1;&lol1;&lol1;&lol1;"><!ENTITY lol3 "&lol2;&lol2;&lol2;&lol2;&lol2;&lol2;&lol2;&lol2;&lol2;&lol2;"><!ENTITY lol9 "&lol3;&lol3;&lol3;&lol3;&lol3;&lol3;&lol3;&lol3;&lol3;&lol3;">]>`;
  const strings = `<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1"><si><t>x</t></si></sst>`;
  return [
    { name: "empty file (an empty CSV)", bytes: new Uint8Array(0), expect: "read" },
    { name: "zip signature only", bytes: new Uint8Array([0x50, 0x4b, 0x03, 0x04]), expect: "error" },
    { name: "random bytes after a zip signature", bytes: new Uint8Array(Array.from({ length: 4096 }, (_, i) => (i < 4 ? [0x50, 0x4b, 0x03, 0x04][i]! : (i * 2654435761) >>> 24))), expect: "error" },
    { name: "truncated zip", bytes: good.slice(0, Math.floor(good.length / 2)), expect: "error" },
    { name: "zip with a damaged deflate stream", bytes: docxParts(para("Hello world, a sentence long enough to compress. ".repeat(20)), { corrupt: true }), expect: "error" },
    { name: "zip with damaged stored bytes (checksum mismatch)", bytes: docxParts(para("Hello stored"), { corrupt: true, method: 0 }), expect: "error" },
    { name: "zip bomb: 200 MB of zeros in one entry", bytes: zip([{ name: "[Content_Types].xml", data: CT("") }, { name: "word/document.xml", data: zeros }]), expect: "error" },
    { name: "zip bomb: an entry whose header says 10 bytes and inflates to 50 MB", bytes: zip([{ name: "[Content_Types].xml", data: CT("") }, { name: "word/document.xml", data: zeros.subarray(0, 50 * 1024 * 1024), declaredSize: 10 }]), expect: "error" },
    { name: "zip with 20 000 entries", bytes: zip(Array.from({ length: 20_000 }, (_, i) => ({ name: `word/media/x${i}.xml`, data: "<a/>", method: 0 as const }))), expect: "error" },
    { name: "zip with an encrypted entry", bytes: zip([{ name: "[Content_Types].xml", data: CT("") }, { name: "word/document.xml", data: "x", encrypted: true }]), expect: "error" },
    { name: "XXE: external entity to a local file", bytes: docx(para("&xxe;"), '<!DOCTYPE w:document [<!ENTITY xxe SYSTEM "file:///etc/passwd">]>'), expect: "read" },
    { name: "XXE: external entity over the network", bytes: docx(para("&xxe;"), '<!DOCTYPE w:document [<!ENTITY xxe SYSTEM "http://127.0.0.1:9/x">]>'), expect: "read" },
    { name: "billion laughs entity expansion", bytes: docx(para("&lol9;"), laughs), expect: "read" },
    { name: "deeply nested XML (100 000 levels)", bytes: docx(deep), expect: "read" },
    { name: "huge XML: 30 MB document part", bytes: docx(para("word ".repeat(6_000_000))), expect: "read" },
    { name: "huge shared string table (200 000 strings)", bytes: xlsx('<row r="1"><c r="A1" t="s"><v>199999</v></c></row>', `<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">${"<si><t>s</t></si>".repeat(200_000)}</sst>`), expect: "read" },
    { name: "shared string index past the table", bytes: xlsx('<row r="1"><c r="A1" t="s"><v>99</v></c><c r="B1" t="s"><v>-1</v></c><c r="C1" t="s"><v>x</v></c></row>', strings), expect: "read" },
    { name: "encrypted Office file (compound file)", bytes: compoundFile("EncryptionInfo"), expect: "error" },
    { name: "legacy binary .doc (compound file)", bytes: compoundFile("WordDocument"), expect: "error" },
    { name: "macro-enabled workbook (.xlsm)", bytes: xlsx('<row r="1"><c r="A1" t="inlineStr"><is><t>macro book</t></is></c></row>', undefined, { macro: true }), expect: "read" },
    { name: "Strict OOXML workbook", bytes: xlsx('<row r="1"><c r="A1" t="inlineStr"><is><t>strict</t></is></c></row>', undefined, { strict: true }), expect: "read" },
    { name: "OpenDocument text (.odt)", bytes: zip([{ name: "mimetype", data: "application/vnd.oasis.opendocument.text", method: 0 }, { name: "content.xml", data: "<office:document-content/>" }]), expect: "error" },
    { name: "OpenDocument spreadsheet (.ods)", bytes: zip([{ name: "mimetype", data: "application/vnd.oasis.opendocument.spreadsheet", method: 0 }, { name: "content.xml", data: "<office:document-content/>" }]), expect: "error" },
    { name: "zip with path traversal names", bytes: zip([{ name: "[Content_Types].xml", data: CT("") }, { name: "../../evil.xml", data: "<a/>" }, { name: "/abs/evil.xml", data: "<a/>" }, { name: "word/document.xml", data: `<w:document xmlns:w="${W}"><w:body>${para("ok")}</w:body></w:document>` }]), expect: "read" },
  ];
}

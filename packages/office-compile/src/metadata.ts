import JSZip from "jszip";

// Package metadata, the same for every format. By default a file carries no
// program name: the libraries write a false application name ("Microsoft
// Excel", "Microsoft Office PowerPoint") and a version into docProps/app.xml,
// here and in the workbooks embedded behind charts; both go. Title, subject,
// language, author and company stay only when the spec gave them.
//
// `provenance` is an opt-in for providers that must mark their output in a
// machine-readable way: custom document properties, never text in the body.

/** Opt-in machine-readable provenance. Off by default. */
export interface ProvenanceOptions {
  /** Written as the `AIGenerator` property; left out when not given. */
  generator?: string;
  /** Written as `AIGeneratedAt` (ISO 8601). Default: the time of the build. */
  date?: Date;
}

/** `true` writes the provenance properties with the defaults. */
export type Provenance = boolean | ProvenanceOptions;

/** IPTC NewsCodes value for media made by a trained model. */
export const DIGITAL_SOURCE_TYPE = "http://cv.iptc.org/newscodes/digitalsourcetype/trainedAlgorithmicMedia";

const CUSTOM_PART = "docProps/custom.xml";
const CUSTOM_TYPE = "application/vnd.openxmlformats-officedocument.custom-properties+xml";
const CUSTOM_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties";
const FMTID = "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}";

/**
 * Removes `<Application>` and `<AppVersion>` from an extended properties part,
 * and empties a `<Company>` the slide library filled with its own name (a deck
 * whose spec names no company).
 */
export function neutralAppProperties(xml: string): string {
  return xml
    .replace(/[ \t]*<Application>[^<]*<\/Application>\s*/g, "")
    .replace(/[ \t]*<AppVersion>[^<]*<\/AppVersion>\s*/g, "")
    .replace(/<Company>\s*PptxGenJS\s*<\/Company>/gi, "<Company></Company>");
}

/** The custom properties `provenance` writes, in order: name, value type, value. */
export function provenanceProperties(p: ProvenanceOptions): Array<[string, "bool" | "lpwstr" | "filetime", string]> {
  const date = (p.date ?? new Date()).toISOString().replace(/\.\d{3}Z$/, "Z");
  const generator: Array<[string, "lpwstr", string]> = p.generator ? [["AIGenerator", "lpwstr", p.generator]] : [];
  return [
    ["AIGenerated", "bool", "true"],
    ...generator,
    ["AIGeneratedAt", "filetime", date],
    ["DigitalSourceType", "lpwstr", DIGITAL_SOURCE_TYPE],
  ];
}

const escapeXml = (s: string) => s.replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;").replaceAll('"', "&quot;");

/** A custom properties part with the provenance properties added to any it already holds (same names replaced). */
export function customPropertiesXml(existing: string | undefined, p: ProvenanceOptions): string {
  const props = provenanceProperties(p);
  const names = new Set(props.map(([n]) => n));
  const kept = [...(existing ?? "").matchAll(/<property\b[^>]*>[\s\S]*?<\/property>/g)]
    .map((m) => m[0])
    .filter((tag) => !names.has(/\bname="([^"]*)"/.exec(tag)?.[1] ?? ""));
  let pid = Math.max(1, ...kept.map((tag) => Number(/\bpid="(\d+)"/.exec(tag)?.[1] ?? 1)));
  const added = props.map(([name, type, value]) => `<property fmtid="${FMTID}" pid="${++pid}" name="${name}"><vt:${type}>${escapeXml(value)}</vt:${type}></property>`);
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">' +
    `${kept.join("")}${added.join("")}</Properties>`
  );
}

async function neutralApp(zip: JSZip): Promise<boolean> {
  const app = zip.file("docProps/app.xml");
  if (!app) return false;
  const xml = await app.async("string");
  const next = neutralAppProperties(xml);
  if (next === xml) return false;
  zip.file("docProps/app.xml", next);
  return true;
}

async function addProvenance(zip: JSZip, p: ProvenanceOptions): Promise<void> {
  zip.file(CUSTOM_PART, customPropertiesXml(await zip.file(CUSTOM_PART)?.async("string"), p));
  const ct = (await zip.file("[Content_Types].xml")?.async("string")) ?? "";
  if (!ct.includes('PartName="/docProps/custom.xml"')) {
    zip.file("[Content_Types].xml", ct.replace("</Types>", `<Override PartName="/${CUSTOM_PART}" ContentType="${CUSTOM_TYPE}"/></Types>`));
  }
  const rels = (await zip.file("_rels/.rels")?.async("string")) ?? "";
  if (!rels.includes(CUSTOM_REL)) {
    const ids = [...rels.matchAll(/\bId="rId(\d+)"/g)].map((m) => Number(m[1]));
    const id = `rId${Math.max(0, ...ids) + 1}`;
    zip.file("_rels/.rels", rels.replace("</Relationships>", `<Relationship Id="${id}" Type="${CUSTOM_REL}" Target="${CUSTOM_PART}"/></Relationships>`));
  }
}

/**
 * The last step of every compiler: no application name or version in the
 * package or in the workbooks embedded in it, and the provenance properties
 * when asked for.
 */
export async function finishMetadata(bytes: Uint8Array, provenance?: Provenance): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes);
  await neutralApp(zip);
  for (const name of Object.keys(zip.files).filter((n) => /\/embeddings\/[^/]+\.xlsx$/.test(n))) {
    const book = await JSZip.loadAsync(await zip.file(name)!.async("uint8array"));
    if (await neutralApp(book)) zip.file(name, await book.generateAsync({ type: "uint8array", compression: "DEFLATE", compressionOptions: { level: 6 } }));
  }
  if (provenance) await addProvenance(zip, provenance === true ? {} : provenance);
  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE", compressionOptions: { level: 6 } });
}

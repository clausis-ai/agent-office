import { readdirSync, readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";

import { readText } from "@vatsonai/office-read";
import JSZip from "jszip";
import { validatePackage } from "@vatsonai/office-render";
import { beforeAll, describe, expect, it } from "vitest";

import extension from "../extension/extension";
import createDeck from "../extension/tools/create_deck";
import createDocument from "../extension/tools/create_document";
import createWorkbook from "../extension/tools/create_workbook";
import writeCsv from "../extension/tools/write_csv";
import { fakeContext, fakeSandbox } from "./helpers";

// The example gallery (examples/files/) must not rot: each example's spec.json
// is run through its tool again, the committed file must still be a valid
// package, and its text must equal the text of the file the tool makes now.
// Bytes are not compared: the files carry their build time.

const filesDir = fileURLToPath(new URL("../../../examples/files/", import.meta.url));
const samplesDir = fileURLToPath(new URL("../../../docs/assets/samples/files/", import.meta.url));
const tools = { create_workbook: createWorkbook, create_deck: createDeck, create_document: createDocument, write_csv: writeCsv } as const;

interface Example {
  slug: string;
  type: "xlsx" | "pptx" | "docx" | "csv";
  tool: keyof typeof tools;
  file: string;
  source: "spec" | "model";
}

const examples: Example[] = readdirSync(filesDir, { withFileTypes: true })
  .filter((d) => d.isDirectory())
  .map((d) => JSON.parse(readFileSync(`${filesDir}${d.name}/example.json`, "utf8")) as Example);

type Tool = { execute: (input: never, ctx: never) => Promise<{ ok: boolean; file?: { path: string } }> };

beforeAll(() => {
  extension({});
});

describe("example files", () => {
  it("has at least two workbooks, two decks, two documents and a CSV made from a spec", () => {
    const count = (type: Example["type"]) => examples.filter((e) => e.source === "spec" && e.type === type).length;
    expect(count("xlsx")).toBeGreaterThanOrEqual(2);
    expect(count("pptx")).toBeGreaterThanOrEqual(2);
    expect(count("docx")).toBeGreaterThanOrEqual(2);
    expect(count("csv")).toBeGreaterThanOrEqual(1);
  });

  it.each(examples.map((e) => [e.slug, e] as const))("%s still matches its spec", async (_slug, ex) => {
    const committed = new Uint8Array(readFileSync(`${filesDir}${ex.slug}/${ex.file}`));
    const input = JSON.parse(readFileSync(`${filesDir}${ex.slug}/spec.json`, "utf8")) as unknown;

    const sandbox = fakeSandbox();
    const output = await (tools[ex.tool] as unknown as Tool).execute(input as never, fakeContext(sandbox));
    expect(output.ok).toBe(true);
    const fresh = sandbox.files.get(output.file!.path)!;

    if (ex.type !== "csv") expect((await validatePackage(committed, ex.type)).issues).toEqual([]);
    const [now, then] = await Promise.all([readText(fresh, { kind: ex.type }), readText(committed, { kind: ex.type })]);
    expect(then.text).toBe(now.text);
  });
});

/** Program, vendor and model names that must not be in a committed file's properties. */
const NAMED = /Microsoft (?:Excel|Office|PowerPoint|Word)|PptxGenJS|xlsxwriter|docx\.js|IronCalc|LibreOffice|OpenAI|Anthropic|Claude|\bGPT|Gemini|DeepSeek/i;

/** The property parts of a package and of the packages embedded in it, as `name: text`. */
async function propertyParts(bytes: Uint8Array, prefix = ""): Promise<string[]> {
  const zip = await JSZip.loadAsync(bytes);
  const out: string[] = [];
  for (const name of Object.keys(zip.files)) {
    const file = zip.file(name);
    if (!file) continue;
    if (/\.(xlsx|pptx|docx)$/.test(name)) out.push(...(await propertyParts(await file.async("uint8array"), `${prefix}${name}!`)));
    else if (/^docProps\/.+\.xml$/.test(name)) out.push(`${prefix}${name}: ${await file.async("string")}`);
  }
  return out;
}

describe("committed example and sample files", () => {
  const office = (dir: string) =>
    readdirSync(dir, { recursive: true, withFileTypes: true })
      .filter((d) => d.isFile() && /\.(xlsx|pptx|docx)$/.test(d.name))
      .map((d) => `${d.parentPath ?? (d as unknown as { path: string }).path}/${d.name}`);

  it("name no program, vendor or model in their document properties", async () => {
    const files = [...office(filesDir), ...office(samplesDir)];
    expect(files.length).toBeGreaterThan(10);
    const hits: string[] = [];
    for (const file of files) {
      for (const part of await propertyParts(new Uint8Array(readFileSync(file)))) {
        const m = NAMED.exec(part);
        if (m) hits.push(`${file.split("/").slice(-2).join("/")} ${part.slice(0, part.indexOf(":"))}: ${m[0]}`);
      }
    }
    expect(hits).toEqual([]);
  });
});

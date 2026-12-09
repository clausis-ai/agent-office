// Writes the generated parts of the docs from the real tool schemas: the
// tools reference (content/docs/reference/tools.mdx) and the field tables and
// example specs of the spec reference pages (between the "generated" markers
// in content/docs/spec/*.mdx). The schemas come from the MCP server itself
// (tools/list over stdio), so the docs show what a model sees.
//
// Needs the packages built first: pnpm build && pnpm --filter docs generate
// --check fails when a generated part is out of date instead of writing it.

import { spawn } from "node:child_process";
import { mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";

const app = fileURLToPath(new URL("..", import.meta.url));
const repo = join(app, "../..");
const check = process.argv.includes("--check");

// ---------------------------------------------------------------------------
// 1. Ask the MCP server for its tools.

async function listTools() {
  const cwd = realpathSync(mkdtempSync(join(tmpdir(), "office-docs-")));
  const cli = join(repo, "packages/office-mcp/dist/cli.js");
  const child = spawn(process.execPath, [cli], { cwd, stdio: ["pipe", "pipe", "ignore"] });
  const waiting = new Map();
  let buffer = "";
  child.stdout.on("data", (chunk) => {
    buffer += chunk;
    let end;
    while ((end = buffer.indexOf("\n")) >= 0) {
      const line = buffer.slice(0, end).trim();
      buffer = buffer.slice(end + 1);
      if (!line) continue;
      const message = JSON.parse(line);
      waiting.get(message.id)?.(message);
    }
  });
  const send = (message) => child.stdin.write(JSON.stringify(message) + "\n");
  const call = (id, method, params) =>
    new Promise((resolve, reject) => {
      const timer = setTimeout(() => reject(new Error(method + " timed out")), 20_000);
      waiting.set(id, (message) => {
        clearTimeout(timer);
        message.error ? reject(new Error(message.error.message)) : resolve(message.result);
      });
      send({ jsonrpc: "2.0", id, method, params });
    });
  try {
    await call(1, "initialize", { protocolVersion: "2025-06-18", capabilities: {}, clientInfo: { name: "docs-generate", version: "0" } });
    send({ jsonrpc: "2.0", method: "notifications/initialized" });
    const { tools } = await call(2, "tools/list", {});
    // The descriptions name the folders the server may read; show them as the defaults.
    const clean = (text) => text.split(cwd + "/office-output").join("./office-output").split(cwd).join("the working directory");
    return JSON.parse(clean(JSON.stringify(tools)));
  } finally {
    child.kill();
    rmSync(cwd, { recursive: true, force: true });
  }
}

// ---------------------------------------------------------------------------
// 2. JSON Schema to MDX tables.

/**
 * A code span for an MDX table cell. GFM splits table cells on every pipe
 * not escaped as \|, and a code span cannot hold a literal backslash
 * followed by a pipe, so text with either character becomes an inline
 * <code> element whose JS string spells both as escapes.
 */
function codeSpan(text) {
  const value = String(text);
  if (!/[|\\]/.test(value)) return "\x60" + value + "\x60";
  const literal = JSON.stringify(value).replace(/\\\\/g, "\\x5c").replace(/\|/g, "\\x7c");
  return "<code>{" + literal + "}</code>";
}

/** Escapes text for an MDX table cell; code spans keep their text. */
function cell(text = "") {
  return String(text)
    .replace(/\s+/g, " ")
    .split(/(\x60[^\x60]*\x60)/)
    .map((part, i) =>
      i % 2 === 1
        ? codeSpan(part.slice(1, -1))
        : part.replace(/\\/g, "\\\\").replace(/[{}]/g, (c) => "\\" + c).replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/\|/g, "\\|"),
    )
    .join("")
    .trim();
}

function code(text) {
  return codeSpan(text);
}

class Schema {
  constructor(root) {
    this.root = root;
  }
  resolve(s) {
    let seen = 0;
    while (s?.$ref && seen++ < 20) {
      const extra = { ...s };
      delete extra.$ref;
      const target = s.$ref
        .replace(/^#\/?/, "")
        .split("/")
        .filter(Boolean)
        .reduce((node, key) => node?.[key.replace(/~1/g, "/").replace(/~0/g, "~")], this.root);
      s = target ? { ...target, ...(extra.description ? { description: extra.description } : {}) } : {};
    }
    return s ?? {};
  }
  typeOf(raw) {
    const s = this.resolve(raw);
    if ("const" in s) return JSON.stringify(s.const);
    if (s.enum) return s.enum.map((v) => JSON.stringify(v)).join(" | ");
    const union = s.anyOf ?? s.oneOf;
    if (union) return [...new Set(union.map((u) => this.typeOf(u)))].join(" | ");
    const types = Array.isArray(s.type) ? s.type : [s.type];
    return types
      .map((type) => {
        if (type === "array") {
          const inner = s.items ? this.typeOf(s.items) : "unknown";
          return (inner.includes(" | ") ? "(" + inner + ")" : inner) + "[]";
        }
        if (type === "object") return s.properties ? "object" : "record";
        return type ?? "unknown";
      })
      .join(" | ");
  }
  limits(raw) {
    const s = this.resolve(raw);
    const out = [];
    if (s.minLength !== undefined && s.minLength > 1) out.push("min " + s.minLength + " chars");
    if (s.maxLength !== undefined) out.push("max " + s.maxLength.toLocaleString("en-US") + " chars");
    if (s.minimum !== undefined) out.push("min " + s.minimum);
    if (s.maximum !== undefined) out.push("max " + s.maximum.toLocaleString("en-US"));
    if (s.minItems !== undefined && s.minItems > 0) out.push("at least " + s.minItems);
    if (s.maxItems !== undefined) out.push("at most " + s.maxItems.toLocaleString("en-US"));
    return out.join(", ");
  }
  /** The object variants of a schema (itself, or the objects in its union), with their discriminator. */
  variants(raw) {
    const s = this.resolve(raw);
    const union = s.anyOf ?? s.oneOf;
    const list = (union ? union.map((u) => this.resolve(u)) : [s]).filter((v) => v.type === "object" && v.properties);
    if (list.length < 2) return list.map((v) => ({ schema: v, label: "" }));
    const key = ["kind", "op", "type"].find((k) => list.every((v) => "const" in this.resolve(v.properties[k] ?? {})));
    return list.map((v, i) => ({ schema: v, label: key ? key + ": " + JSON.stringify(this.resolve(v.properties[key]).const) : "variant " + (i + 1) }));
  }
}

/**
 * Renders an object schema as a table, then its nested objects as sections.
 * links: property paths to show as a link instead of expanding.
 */
function renderObject(schema, { path, level, depth, maxDepth, links = {}, seen = new Set(), skipHeading = false }) {
  const s = schema.resolve(path.schema);
  const lines = [];
  if (!skipHeading) {
    lines.push("#".repeat(Math.min(level, 4)) + " " + path.title, "");
    if (s.description) lines.push(cell(s.description), "");
  }
  const required = new Set(s.required ?? []);
  lines.push("| Field | Type | Description |", "|---|---|---|");
  const children = [];
  for (const [key, raw] of Object.entries(s.properties ?? {})) {
    const p = schema.resolve(raw);
    const childPath = path.name ? path.name + "." + key : key;
    // The objects to expand: the field itself, the items of an array, and the items of array alternatives in a union.
    const union = p.anyOf ?? p.oneOf;
    const targets =
      p.type === "array" && p.items
        ? [{ schema: p.items, suffix: "[]" }]
        : [
            { schema: raw, suffix: "" },
            ...(union ?? [])
              .map((u) => schema.resolve(u))
              .filter((u) => u.type === "array" && u.items)
              .map((u) => ({ schema: u.items, suffix: "[]" })),
          ];
    const variants = targets.flatMap(({ schema: target, suffix }) => schema.variants(target).map((variant) => ({ ...variant, suffix })));
    // A link stands in for the objects a field holds; a field of the same name that holds none keeps its row as it is.
    const link = variants.length ? links[childPath] : undefined;
    const limits = schema.limits(raw);
    let type = code(schema.typeOf(raw));
    if (limits) type += " (" + limits + ")";
    let description = cell(p.description ?? "");
    if (link) description = (description ? description.replace(/[^.!?]$/, (c) => c + ".") + " " : "") + "See [" + link.text + "](" + link.href + ").";
    lines.push("| " + code(key) + (required.has(key) ? "" : "?") + " | " + type + " | " + description + " |");
    if (link || depth >= maxDepth) continue;
    for (const variant of variants) {
      if (seen.has(variant.schema)) continue;
      seen.add(variant.schema);
      const name = childPath + variant.suffix;
      children.push({ name, title: code(name) + (variant.label ? " " + code(variant.label) : ""), schema: variant.schema });
    }
  }
  lines.push("");
  for (const child of children) {
    lines.push(...renderObject(schema, { path: child, level: level + 1, depth: depth + 1, maxDepth, links, seen }));
  }
  return lines;
}

// ---------------------------------------------------------------------------
// 3. The pages.

const GROUPS = [
  { title: "Create", tools: ["create_workbook", "create_deck", "create_document", "write_csv"] },
  { title: "Edit", tools: ["edit_workbook", "edit_document", "edit_deck"] },
  { title: "Inspect", tools: ["read_text", "preview_file", "extract_style", "export_pdf"] },
];

/** What each tool returns. The model sees this as text; hosts get the file too. */
const RESULTS = {
  create_workbook:
    "The path of the saved \x60.xlsx\x60, a one-line summary (sheets, charts, formulas and how they were recalculated), the sheets as text with their computed values, today's date, the number of \x60[[placeholders]]\x60 left, and findings to fix. A spec that fails its checks makes no file: the result is an error that lists what to fix.",
  create_deck:
    "The path of the saved \x60.pptx\x60, a summary (slide count, size and kinds), today's date, the number of placeholders, and findings such as text that does not fit. With a template, writing-style findings too.",
  create_document:
    "The path of the saved \x60.docx\x60, a summary (pages, headings, tables), today's date, the number of placeholders, and findings. With a template, writing-style findings too.",
  write_csv: "The path of the saved \x60.csv\x60 and a summary (rows, columns, delimiter, byte order mark).",
  edit_workbook:
    "The edited \x60.xlsx\x60 (a new file, or the same file with \x60inPlace\x60 and a \x60.bak\x60 copy), the list of changes, the parts that changed, and recalculated values. Everything the plan does not touch stays byte-identical. An anchor that is not found comes back with the closest matches.",
  edit_document: "The edited \x60.docx\x60 and the list of changes; with \x60track\x60, the changes are Word tracked changes.",
  edit_deck: "The edited \x60.pptx\x60 and the list of changes. New slides use the deck's own layouts and theme colours.",
  read_text:
    "One line that names the file, its kind and length, whether the text was cut and which hidden content it has, then the text. Workbooks come back sheet by sheet as rows of cells, decks slide by slide with speaker notes, documents in reading order.",
  preview_file:
    "An outline per slide, sheet or page and layout findings, each with the spec change that fixes it. The result says which level ran (1, 1.5 or 2). With \x60images\x60, PNG images of up to six pages.",
  extract_style: "Up to 25 plain rules for the file's look and writing, and the full style profile. Pass the same file as \x60template\x60 to a create tool.",
  export_pdf:
    "The path of a \x60.pdf\x60 next to the made files. LibreOffice renders it (PDF/A-2b with \x60pdfA\x60); without LibreOffice, a deck is drawn as images and other kinds return an error.",
};

const SPEC_LINKS = {
  create_workbook: { "spec": { text: "Workbook spec", href: "/docs/spec/workbook" } },
  create_deck: { "spec": { text: "Deck spec", href: "/docs/spec/deck" } },
  create_document: { "spec": { text: "Document spec", href: "/docs/spec/document" } },
  // New sheets, blocks and slides in an edit plan take the same shape as in a spec.
  edit_workbook: { "plan.ops[].sheet": { text: "Workbook spec", href: "/docs/spec/workbook" } },
  edit_document: { "plan.ops[].blocks": { text: "Document spec", href: "/docs/spec/document" } },
  edit_deck: { "plan.ops[].slide": { text: "Deck spec", href: "/docs/spec/deck" } },
};

function toolsPage(tools) {
  const byName = new Map(tools.map((t) => [t.name, t]));
  const out = [
    "---",
    "title: Tools reference",
    "description: The eleven tools, their inputs and what they return. Generated from the schemas the MCP server sends to the model.",
    "icon: Wrench",
    "---",
    "",
    "{/* Generated by apps/docs/scripts/generate.mjs from the office-mcp tools/list. Do not edit by hand. */}",
    "",
    "The same eleven tools run in every host: the MCP server, the AI SDK and eve. Their names have no prefix; a host may add one (eve shows \x60office__create_workbook\x60, an MCP client may show \x60mcp__office__create_workbook\x60).",
    "",
    "The descriptions below are the text the model reads. The inputs are the JSON Schema of each tool, flattened into tables. A field with \x60?\x60 is optional.",
    "",
  ];
  for (const group of GROUPS) {
    out.push("- **" + group.title + ":** " + group.tools.map((name) => "[" + code(name) + "](#" + name + ")").join(", "));
  }
  out.push("");
  for (const group of GROUPS) {
    for (const name of group.tools) {
      const tool = byName.get(name);
      if (!tool) throw new Error("tools/list has no " + name);
      const schema = new Schema(tool.inputSchema);
      const hints = tool.annotations ?? {};
      out.push("## " + code(name), "");
      out.push("**" + cell(tool.title) + ".** " + (hints.readOnlyHint ? "Reads only." : "Writes a file.") + " " + group.title + " tool.", "");
      out.push("> " + cell(tool.description), "");
      out.push("### Input", "");
      const edit = group.title === "Edit";
      out.push(
        ...renderObject(schema, {
          path: { name: "", title: "", schema: tool.inputSchema },
          level: 4,
          depth: 0,
          maxDepth: edit ? 3 : 0,
          links: SPEC_LINKS[name] ?? {},
          skipHeading: true,
        }),
      );
      out.push("### Result", "", RESULTS[name] ?? "", "");
    }
  }
  return out.join("\n").replace(/\n{3,}/g, "\n\n");
}

const SPEC_PAGES = [
  { file: "workbook", tool: "create_workbook", at: "spec", example: "cash-flow-plan" },
  { file: "deck", tool: "create_deck", at: "spec", example: "quarterly-update" },
  { file: "document", tool: "create_document", at: "spec", example: "expense-policy" },
  { file: "csv", tool: "write_csv", at: null, example: "invoice-list" },
];

function fieldsFor(tools, page) {
  const tool = tools.find((t) => t.name === page.tool);
  const schema = new Schema(tool.inputSchema);
  const root = page.at ? tool.inputSchema.properties[page.at] : tool.inputSchema;
  return renderObject(schema, { path: { name: "", title: "", schema: root }, level: 3, depth: 0, maxDepth: 6, skipHeading: true }).join("\n");
}

function exampleFor(page) {
  const json = readFileSync(join(repo, "examples/files", page.example, "spec.json"), "utf8").trim();
  return "\x60\x60\x60json title=\"examples/files/" + page.example + "/spec.json\"\n" + json + "\n\x60\x60\x60";
}

function replaceRegion(text, name, body, file) {
  const start = "{/* generated:" + name + " */}";
  const end = "{/* /generated:" + name + " */}";
  const a = text.indexOf(start);
  const b = text.indexOf(end);
  if (a < 0 || b < a) throw new Error(file + ": no " + start + " ... " + end + " region");
  return text.slice(0, a + start.length) + "\n\n" + body.trim() + "\n\n" + text.slice(b);
}

// ---------------------------------------------------------------------------

const tools = await listTools();
const writes = [[join(app, "content/docs/reference/tools.mdx"), toolsPage(tools).trim() + "\n"]];
for (const page of SPEC_PAGES) {
  const file = join(app, "content/docs/spec", page.file + ".mdx");
  let text = readFileSync(file, "utf8");
  text = replaceRegion(text, "fields", fieldsFor(tools, page), file);
  text = replaceRegion(text, "example", exampleFor(page), file);
  writes.push([file, text]);
}

const stale = [];
for (const [file, text] of writes) {
  let current = null;
  try {
    current = readFileSync(file, "utf8");
  } catch {}
  if (current === text) continue;
  if (check) stale.push(file.slice(app.length));
  else writeFileSync(file, text);
}
if (check && stale.length) {
  console.error("generated docs are out of date (run pnpm --filter docs generate):\n" + stale.join("\n"));
  process.exit(1);
}
console.log(check ? "generated docs are up to date" : "wrote " + writes.length + " files");

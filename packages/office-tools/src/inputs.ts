import type { ResolvedImage } from "@vatsonai/office-compile";

import { readInput, type ToolHost } from "./host";

// Inputs the create tools read through the host: table rows from a CSV file
// (`rowsFrom`, for large exports that should not pass through the model) and
// images given as file paths.

/** Largest CSV a table loads. */
export const MAX_CSV_BYTES = 64 * 1024 * 1024;
/** Largest image a deck embeds. */
export const MAX_IMAGE_BYTES = 10 * 1024 * 1024;

/** RFC 4180 rows; `;` or tab is used when the first line has more of it than commas. */
export function parseCsv(text: string): string[][] {
  const first = text.slice(0, text.indexOf("\n") >>> 0);
  const count = (ch: string) => first.split(ch).length - 1;
  const sep = count(";") > count(",") ? ";" : count("\t") > count(",") ? "\t" : ",";
  const rows: string[][] = [];
  let row: string[] = [];
  let cell = "";
  let quoted = false;
  for (let i = text.charCodeAt(0) === 0xfeff ? 1 : 0; i < text.length; i++) {
    const ch = text[i]!;
    if (quoted) {
      if (ch === '"' && text[i + 1] === '"') (cell += '"'), i++;
      else if (ch === '"') quoted = false;
      else cell += ch;
    } else if (ch === '"' && cell === "") quoted = true;
    else if (ch === sep) row.push(cell), (cell = "");
    else if (ch === "\n" || ch === "\r") {
      if (ch === "\r" && text[i + 1] === "\n") i++;
      row.push(cell);
      rows.push(row);
      row = [];
      cell = "";
    } else cell += ch;
  }
  if (cell !== "" || row.length) row.push(cell), rows.push(row);
  return rows;
}

/** "1234.5", "-12", "1e3" as numbers; everything else (ids with leading zeros, dates, text) stays text. */
function value(cell: string): string | number | null {
  if (cell === "") return null;
  if (/^-?(0|[1-9]\d*)(\.\d+)?([eE][-+]?\d+)?$/.test(cell.trim())) return Number(cell);
  return cell;
}

interface TableLike {
  columns: { header: string }[];
  rows: unknown[];
  rowsFrom?: string;
}

/**
 * Loads every table's `rowsFrom` CSV into its rows. The first line is skipped
 * when it repeats the column headers. Returns an error message, or null.
 */
export async function loadTableRows(spec: { sheets: { tables?: TableLike[] }[] }, host: ToolHost): Promise<string | null> {
  for (const sheet of spec.sheets) {
    for (const table of sheet.tables ?? []) {
      if (!table.rowsFrom) continue;
      const read = await readInput(host, table.rowsFrom, MAX_CSV_BYTES);
      if (!read.ok) return `rowsFrom: ${read.error.replace(/^No file/, "no file").replace(/^The file/, table.rowsFrom)}`;
      const rows = parseCsv(new TextDecoder().decode(read.bytes)).filter((r) => r.some((c) => c !== ""));
      const head = rows[0]?.map((c) => c.trim().toLowerCase()) ?? [];
      if (table.columns.every((c, i) => head[i] === c.header.trim().toLowerCase())) rows.shift();
      const width = table.columns.length;
      table.rows = rows.map((r) => Array.from({ length: width }, (_, i) => value(r[i] ?? "")));
      delete table.rowsFrom;
    }
  }
  return null;
}

const IMAGE_TYPES: Record<string, string> = { png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", gif: "image/gif", svg: "image/svg+xml" };

/** Images given as file paths (`/workspace/logo.png`, `office/chart.svg`) as data URIs; null for a URL or an unreadable file. */
export function hostImages(host: ToolHost, types: Record<string, string> = IMAGE_TYPES): (src: string) => Promise<ResolvedImage | null> {
  return async (src) => {
    if (/^[a-z][a-z0-9+.-]*:/i.test(src)) return null;
    const type = types[src.split(".").pop()!.toLowerCase()];
    if (!type) return null;
    const read = await readInput(host, src, MAX_IMAGE_BYTES);
    if (!read.ok) return null;
    return { dataUri: `data:${type};base64,${Buffer.from(read.bytes).toString("base64")}` };
  };
}

/** Image types a Word document embeds (no GIF). */
export const DOCUMENT_IMAGE_TYPES: Record<string, string> = { png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", svg: "image/svg+xml" };

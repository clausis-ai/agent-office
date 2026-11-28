import { loadRasteriser } from "@vatsonai/office-render";
import { type ImageResolver, imageSize } from "../pptx/image";

// Image intake for the document compiler. Like the deck, the compiler never
// fetches: `data:` URIs are read here, anything else goes through the caller's
// resolver. SVG keeps a PNG beside it for applications that cannot draw SVG;
// when the spec gives none, the SVG is drawn to PNG here.

export type RasterType = "png" | "jpg" | "gif";

export interface DocImage {
  type: RasterType | "svg";
  data: Uint8Array;
  /** SVG only: the PNG or JPEG Word shows where it cannot draw SVG. */
  fallback?: { type: RasterType; data: Uint8Array };
  /** Intrinsic size in pixels at 96 to the inch. */
  width: number;
  height: number;
}

/** Larger images are left out with a finding: a document that big mails badly and opens slowly. */
export const MAX_IMAGE_BYTES = 10 * 1024 * 1024;
/** An image is at most this share of the text height, so its caption fits on the page with it. */
export const MAX_IMAGE_HEIGHT_SHARE = 0.7;

const DATA_URI = /^data:image\/(png|jpeg|jpg|gif|svg\+xml)(;base64)?,(.*)$/s;

function rasterType(mime: string): RasterType | null {
  if (mime === "png") return "png";
  if (mime === "jpeg" || mime === "jpg") return "jpg";
  if (mime === "gif") return "gif";
  return null;
}

function decode(uri: string): { mime: string; bytes: Uint8Array } | null {
  const m = DATA_URI.exec(uri.trim());
  if (!m) return null;
  const bytes = m[2] ? new Uint8Array(Buffer.from(m[3].replace(/\s+/g, ""), "base64")) : new TextEncoder().encode(decodeURIComponent(m[3]));
  return { mime: m[1], bytes };
}

/** Length in CSS pixels of an SVG width/height attribute ("120", "120px", "2in", "50mm", "36pt"); null for percentages. */
function svgLength(value: string | undefined): number | null {
  const m = value && /^\s*([\d.]+)\s*(px|pt|in|cm|mm)?\s*$/.exec(value);
  if (!m) return null;
  const n = Number(m[1]);
  const per = { px: 1, pt: 96 / 72, in: 96, cm: 96 / 2.54, mm: 96 / 25.4 }[(m[2] ?? "px") as "px"];
  return n > 0 ? n * per : null;
}

/** Pixel size of an SVG from its width and height, else its viewBox; 600 x 400 when it gives neither. */
export function svgSize(svg: string): { width: number; height: number } {
  const root = /<svg\b[^>]*>/i.exec(svg)?.[0] ?? "";
  const attr = (name: string) => new RegExp(`\\s${name}\\s*=\\s*["']([^"']*)["']`, "i").exec(root)?.[1];
  const box = attr("viewBox")?.trim().split(/[\s,]+/).map(Number);
  const vb = box && box.length === 4 && box[2]! > 0 && box[3]! > 0 ? { width: box[2]!, height: box[3]! } : null;
  const w = svgLength(attr("width"));
  const h = svgLength(attr("height"));
  if (w && h) return { width: w, height: h };
  if (vb && w) return { width: w, height: (w * vb.height) / vb.width };
  if (vb && h) return { width: (h * vb.width) / vb.height, height: h };
  return vb ?? { width: 600, height: 400 };
}

/** The image a block's `src` names, or why it cannot be used. */
export async function loadDocImage(src: string, fallback: string | undefined, resolver?: ImageResolver): Promise<DocImage | { error: string }> {
  let uri = src;
  if (!src.startsWith("data:")) {
    const resolved = resolver ? await resolver(src) : null;
    if (!resolved) return { error: `Image "${src.slice(0, 80)}" was not resolved; pass a data: URI or give the tool a resolver` };
    uri = resolved.dataUri;
  }
  const decoded = decode(uri);
  if (!decoded) return { error: "Image is not a PNG, JPEG, GIF or SVG data: URI" };
  if (decoded.bytes.length > MAX_IMAGE_BYTES) return { error: `Image is ${(decoded.bytes.length / 1048576).toFixed(1)} MB; the limit is ${MAX_IMAGE_BYTES / 1048576} MB, resize it` };
  if (decoded.mime === "svg+xml") {
    const svg = new TextDecoder().decode(decoded.bytes);
    if (!/<svg\b/i.test(svg)) return { error: "SVG image has no <svg> element" };
    const size = svgSize(svg);
    let fb: DocImage["fallback"];
    if (fallback) {
      const f = decode(fallback);
      const t = f && rasterType(f.mime);
      if (!f || !t) return { error: "SVG fallback is not a PNG or JPEG data: URI" };
      fb = { type: t, data: f.bytes };
    } else {
      try {
        const r = await loadRasteriser();
        fb = { type: "png", data: r.render(svg, Math.min(2000, Math.max(200, Math.round(size.width * 2)))) };
      } catch (e) {
        return { error: `SVG image could not be drawn to its PNG fallback: ${(e as Error).message.slice(0, 120)}` };
      }
    }
    return { type: "svg", data: decoded.bytes, fallback: fb, ...size };
  }
  const type = rasterType(decoded.mime)!;
  const size = imageSize(decoded.bytes);
  if (!size) return { error: "Image data is damaged: its size cannot be read" };
  return { type, data: decoded.bytes, ...size };
}

/**
 * Display size in pixels: `widthPct` of the text width, else the image's own
 * size, never wider than the text or taller than `MAX_IMAGE_HEIGHT_SHARE` of it.
 */
export function displaySize(image: { width: number; height: number }, textPx: { width: number; height: number }, widthPct?: number): { width: number; height: number } {
  let width = widthPct ? (textPx.width * widthPct) / 100 : Math.min(image.width, textPx.width);
  let height = (width * image.height) / image.width;
  const maxH = textPx.height * MAX_IMAGE_HEIGHT_SHARE;
  if (height > maxH) {
    width = (width * maxH) / height;
    height = maxH;
  }
  return { width: Math.round(width), height: Math.round(height) };
}

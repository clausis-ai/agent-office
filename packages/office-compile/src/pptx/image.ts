// Image intake for the deck compiler. The compiler never fetches: `data:` URIs
// are used as-is, anything else (https URLs, `asset:<id>`) goes through the
// caller's resolver so network and storage access stay in the tool layer.

export interface ResolvedImage {
  /** `data:image/png;base64,...` (png, jpeg or gif). */
  dataUri: string;
  /** Intrinsic size in pixels; sniffed from the bytes when omitted. */
  width?: number;
  height?: number;
}

export type ImageResolver = (src: string) => Promise<ResolvedImage | null>;

const DATA_URI = /^data:(image\/(?:png|jpeg|jpg|gif|svg\+xml));base64,([A-Za-z0-9+/=\s]+)$/;

export function parseDataUri(src: string): { mime: string; bytes: Uint8Array } | null {
  const m = DATA_URI.exec(src);
  if (!m) return null;
  return { mime: m[1], bytes: new Uint8Array(Buffer.from(m[2].replace(/\s+/g, ""), "base64")) };
}

/** Size of an SVG from its width/height, else its viewBox; null when it gives neither. */
export function svgSize(svg: string): { width: number; height: number } | null {
  const root = /<svg\b[^>]*>/.exec(svg)?.[0] ?? "";
  const num = (name: string) => {
    const m = new RegExp(`\\b${name}="([\\d.]+)(px)?"`).exec(root);
    return m ? Number(m[1]) : undefined;
  };
  const w = num("width");
  const h = num("height");
  if (w && h) return { width: w, height: h };
  const vb = /\bviewBox="[-\d.]+[\s,]+[-\d.]+[\s,]+([\d.]+)[\s,]+([\d.]+)"/.exec(root);
  return vb ? { width: Number(vb[1]), height: Number(vb[2]) } : null;
}

/** Pixel size from a PNG IHDR, GIF header, JPEG SOF marker or SVG root; null when unrecognised. */
export function imageSize(bytes: Uint8Array): { width: number; height: number } | null {
  if (bytes.length > 4 && /^\s*(<\?xml|<svg|<!--)/.test(new TextDecoder().decode(bytes.subarray(0, 64)))) {
    return svgSize(new TextDecoder().decode(bytes));
  }
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  if (bytes.length >= 24 && bytes[0] === 0x89 && bytes[1] === 0x50 && bytes[2] === 0x4e && bytes[3] === 0x47) {
    return { width: view.getUint32(16), height: view.getUint32(20) };
  }
  if (bytes.length >= 10 && bytes[0] === 0x47 && bytes[1] === 0x49 && bytes[2] === 0x46) {
    return { width: view.getUint16(6, true), height: view.getUint16(8, true) };
  }
  if (bytes.length >= 4 && bytes[0] === 0xff && bytes[1] === 0xd8) {
    let i = 2;
    while (i + 9 < bytes.length) {
      if (bytes[i] !== 0xff) {
        i++;
        continue;
      }
      const marker = bytes[i + 1];
      // SOF0..SOF15 except DHT (C4), JPG (C8) and DAC (CC) carry the frame size.
      if (marker >= 0xc0 && marker <= 0xcf && marker !== 0xc4 && marker !== 0xc8 && marker !== 0xcc) {
        return { height: view.getUint16(i + 5), width: view.getUint16(i + 7) };
      }
      i += 2 + view.getUint16(i + 2);
    }
  }
  return null;
}

/** Largest box with the image's aspect ratio inside `box`, centred. */
export function containBox(
  size: { width: number; height: number } | null,
  box: { x: number; y: number; w: number; h: number },
): { x: number; y: number; w: number; h: number } {
  if (!size || size.width <= 0 || size.height <= 0) return box;
  const scale = Math.min(box.w / size.width, box.h / size.height);
  const w = size.width * scale;
  const h = size.height * scale;
  return { x: box.x + (box.w - w) / 2, y: box.y + (box.h - h) / 2, w, h };
}

export async function resolveImage(src: string, resolver?: ImageResolver): Promise<ResolvedImage | null> {
  const direct = parseDataUri(src);
  const resolved = direct ? { dataUri: src } : resolver ? await resolver(src) : null;
  if (!resolved) return null;
  if (resolved.width && resolved.height) return resolved;
  const parsed = parseDataUri(resolved.dataUri);
  const size = parsed ? imageSize(parsed.bytes) : null;
  return size ? { ...resolved, ...size } : resolved;
}

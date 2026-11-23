import { readFile } from "node:fs/promises";
import { createRequire } from "node:module";
import { inflateSync } from "node:zlib";
import { breakLines, LINE_EM } from "../text-measure";
import { tableRowHeights, type DeckChart, type DeckModel, type DeckPara, type DeckShape, type DeckSlide } from "./deck";
import type { PreviewImage } from "./types";

// Level 1.5 for decks: each slide drawn from the file's own shapes as SVG and
// rasterised with resvg (WebAssembly by default; the native binding when it is
// installed). Line breaks come from the engine's text measurement
// (`breakLines`), so text that does not fit is drawn past its box, the way
// LibreOffice draws it. Glyphs are Roboto (Apache-2.0), not the deck's font:
// widths differ a little from PowerPoint's. Charts are drawn simply (bars,
// lines, pies from the cached values).

const esc = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
const hex = (c: string | undefined, fallback: string) => `#${c && /^[0-9A-F]{6}$/i.test(c) ? c : fallback}`;
const n2 = (v: number) => Math.round(v * 100) / 100;
const PALETTE = ["1F4E79", "D97706", "0F766E", "7C3AED", "B91C1C", "4B5563"];

function textLines(paras: readonly DeckPara[], x: number, top: number, width: number, anchor: DeckShape["anchor"], room: number): string {
  const laid = paras.map((p) => ({ p, lines: p.text.trim() ? breakLines(p.text, Math.max(0.1, (width - p.marLPt) / 72), p.sizePt, p.bold) : [""] }));
  const lh = (p: DeckPara) => p.lnPt ?? p.sizePt * LINE_EM * p.lnSpc;
  const height = laid.reduce((h, { p, lines }, i) => h + lines.length * lh(p) + (i > 0 ? p.spcBefPt : 0) + (i < laid.length - 1 ? p.spcAftPt : 0), 0);
  let y = anchor === "b" ? top + room - height : anchor === "ctr" ? top + (room - height) / 2 : top;
  const out: string[] = [];
  laid.forEach(({ p, lines }, i) => {
    if (i > 0) y += p.spcBefPt;
    const run = p.runs.find((r) => r.text.trim()) ?? p.runs[0];
    const fill = hex(run?.color, "1F2937");
    const weight = p.bold ? ' font-weight="700"' : "";
    lines.forEach((line, li) => {
      const baseline = y + lh(p) * 0.8;
      const left = x + p.marLPt;
      if (li === 0 && p.bullet) out.push(`<text x="${n2(x + p.marLPt + p.indentPt)}" y="${n2(baseline)}" font-size="${p.sizePt}" fill="${fill}">${esc(p.bullet)}</text>`);
      const [tx, ta] = p.align === "ctr" ? [x + p.marLPt + (width - p.marLPt) / 2, "middle"] : p.align === "r" ? [x + width, "end"] : [left, "start"];
      if (line) out.push(`<text x="${n2(tx)}" y="${n2(baseline)}" font-size="${p.sizePt}" fill="${fill}" text-anchor="${ta}"${weight}>${esc(line)}</text>`);
      y += lh(p);
    });
    if (i < laid.length - 1) y += p.spcAftPt;
  });
  return out.join("");
}

function geometry(s: DeckShape): string {
  const fill = s.fill ? hex(s.fill, "FFFFFF") : "none";
  const stroke = s.line ? ` stroke="${hex(s.line, "000000")}" stroke-width="${n2(Math.max(0.5, s.lineW))}"` : "";
  if (s.kind === "line") return `<line x1="${n2(s.x)}" y1="${n2(s.y)}" x2="${n2(s.x + s.w)}" y2="${n2(s.y + s.h)}" stroke="${hex(s.line, "9CA3AF")}" stroke-width="${n2(Math.max(0.75, s.lineW))}"/>`;
  if (fill === "none" && !stroke) return "";
  if (s.geom === "ellipse") return `<ellipse cx="${n2(s.x + s.w / 2)}" cy="${n2(s.y + s.h / 2)}" rx="${n2(s.w / 2)}" ry="${n2(s.h / 2)}" fill="${fill}"${stroke}/>`;
  const r = s.geom === "roundRect" ? ` rx="${n2(Math.min(s.w, s.h) * 0.12)}"` : "";
  return `<rect x="${n2(s.x)}" y="${n2(s.y)}" width="${n2(s.w)}" height="${n2(s.h)}"${r} fill="${fill}"${stroke}/>`;
}

function table(s: DeckShape): string {
  const t = s.table!;
  const heights = tableRowHeights(s);
  const out: string[] = [];
  let y = s.y;
  t.rows.forEach((row, ri) => {
    let x = s.x;
    let col = 0;
    for (const c of row.cells) {
      const w = t.cols.slice(col, col + c.span).reduce((a, b) => a + b, 0);
      col += c.span;
      out.push(`<rect x="${n2(x)}" y="${n2(y)}" width="${n2(w)}" height="${n2(heights[ri]!)}" fill="${c.fill ? hex(c.fill, "FFFFFF") : "none"}" stroke="#D1D5DB" stroke-width="0.5"/>`);
      out.push(textLines(c.paras, x + c.mar.l, y + c.mar.t, w - c.mar.l - c.mar.r, "t", heights[ri]! - c.mar.t - c.mar.b));
      x += w;
    }
    y += heights[ri]!;
  });
  return out.join("");
}

export function chartSvg(s: DeckShape): string {
  const c: DeckChart = s.chart!;
  const out: string[] = [`<rect x="${n2(s.x)}" y="${n2(s.y)}" width="${n2(s.w)}" height="${n2(s.h)}" fill="none"/>`];
  const color = (i: number) => hex(c.colors[i] || PALETTE[i % PALETTE.length], "1F4E79");
  const font = Math.max(8, Math.min(12, s.h / 22));
  let top = s.y + 4;
  if (c.title) {
    out.push(`<text x="${n2(s.x + s.w / 2)}" y="${n2(top + font + 2)}" font-size="${n2(font + 2)}" font-weight="700" text-anchor="middle" fill="#1F2937">${esc(c.title)}</text>`);
    top += font + 10;
  }
  const values = c.series.flatMap((x) => x.values).filter((v): v is number => v !== null);
  if (!values.length) {
    out.push(`<text x="${n2(s.x + s.w / 2)}" y="${n2(s.y + s.h / 2)}" font-size="${n2(font + 2)}" text-anchor="middle" fill="#9CA3AF">No data</text>`);
    return out.join("");
  }
  if (c.type === "pie" || c.type === "doughnut") {
    const vals = (c.series[0]?.values ?? []).map((v) => Math.max(0, v ?? 0));
    const sum = vals.reduce((a, b) => a + b, 0) || 1;
    const r = Math.min(s.w * 0.6, s.y + s.h - top) / 2 - 6;
    const cx = s.x + s.w * 0.35;
    const cy = (top + s.y + s.h) / 2;
    let a = -Math.PI / 2;
    vals.forEach((v, i) => {
      const b = a + (v / sum) * Math.PI * 2;
      const large = b - a > Math.PI ? 1 : 0;
      const p = (t: number) => `${n2(cx + r * Math.cos(t))} ${n2(cy + r * Math.sin(t))}`;
      out.push(vals.length === 1 ? `<circle cx="${n2(cx)}" cy="${n2(cy)}" r="${n2(r)}" fill="${color(i)}"/>` : `<path d="M ${n2(cx)} ${n2(cy)} L ${p(a)} A ${n2(r)} ${n2(r)} 0 ${large} 1 ${p(b)} Z" fill="${color(i)}" stroke="#FFFFFF" stroke-width="1"/>`);
      out.push(`<rect x="${n2(s.x + s.w * 0.72)}" y="${n2(top + 8 + i * (font + 8))}" width="${n2(font)}" height="${n2(font)}" fill="${color(i)}"/><text x="${n2(s.x + s.w * 0.72 + font + 6)}" y="${n2(top + 8 + i * (font + 8) + font * 0.85)}" font-size="${n2(font)}" fill="#374151">${esc(c.categories[i] ?? "")}</text>`);
      a = b;
    });
    return out.join("");
  }
  const legendSeries = c.series.map((ser, si) => ({ ser, si })).filter(({ ser }) => !ser.hidden);
  const legend = legendSeries.length > 1 ? font + 10 : 0;
  const left = s.x + font * 4;
  const hasRight = c.series.some((x) => x.secondary);
  const right = s.x + s.w - (hasRight ? font * 4 : 8);
  const bottom = s.y + s.h - font * 2 - legend;
  const kindOf = (x: DeckChart["series"][number]) => x.kind ?? c.type;
  const stacked = c.grouping === "stacked" || c.grouping === "percentStacked";
  const percent = c.grouping === "percentStacked";
  const cats = Math.max(c.categories.length, ...c.series.map((x) => x.values.length));
  // Bars that stack: per category, the running top of the positive and negative parts.
  const barSeries = c.series.filter((x) => !x.secondary && (kindOf(x) === "column" || kindOf(x) === "bar"));
  const totals = Array.from({ length: cats }, (_, i) => barSeries.reduce((a, x) => a + Math.abs(x.values[i] ?? 0), 0) || 1);
  const scaled = (v: number, i: number) => (percent ? v / totals[i]! : v);
  const primary: number[] = [];
  const secondary: number[] = [];
  if (stacked) {
    for (let i = 0; i < cats; i++) {
      let pos = 0;
      let neg = 0;
      for (const x of barSeries) {
        const v = scaled(x.values[i] ?? 0, i);
        if (v >= 0) pos += v;
        else neg += v;
      }
      primary.push(pos, neg);
    }
  }
  for (const x of c.series) {
    if (stacked && barSeries.includes(x)) continue;
    for (const v of x.values) if (v !== null) (x.secondary ? secondary : primary).push(v);
  }
  const scale = (vals: number[]) => {
    const max = Math.max(0, ...vals);
    const min = Math.min(0, ...vals);
    return { max, min, span: max - min || 1 };
  };
  const p = scale(primary);
  const q = scale(secondary);
  const yOf = (v: number, sec = false) => {
    const k = sec ? q : p;
    return bottom - ((v - k.min) / k.span) * (bottom - top - 6);
  };
  const label = (v: number) => (percent ? `${Math.round(v * 100)}%` : String(Math.round(v * 10) / 10));
  out.push(`<line x1="${n2(left)}" y1="${n2(yOf(0))}" x2="${n2(right)}" y2="${n2(yOf(0))}" stroke="#9CA3AF" stroke-width="0.75"/>`);
  for (const v of [p.max, p.min !== 0 ? p.min : (p.max + p.min) / 2]) out.push(`<text x="${n2(left - 4)}" y="${n2(yOf(v) + font / 3)}" font-size="${n2(font)}" text-anchor="end" fill="#6B7280">${esc(label(v))}</text>`);
  if (hasRight) for (const v of [q.max, (q.max + q.min) / 2]) out.push(`<text x="${n2(right + 4)}" y="${n2(yOf(v, true) + font / 3)}" font-size="${n2(font)}" fill="#6B7280">${esc(String(Math.round(v * 10) / 10))}</text>`);
  const slot = (right - left) / Math.max(1, cats);
  c.categories.forEach((cat, i) => out.push(`<text x="${n2(left + slot * (i + 0.5))}" y="${n2(bottom + font + 4)}" font-size="${n2(font)}" text-anchor="middle" fill="#374151">${esc(cat)}</text>`));
  if (c.type === "bar") {
    // Horizontal bars: categories down the left, values to the right.
    const zero = left + ((0 - p.min) / p.span) * (right - left);
    const rowH = (bottom - top) / Math.max(1, cats);
    c.series.forEach((ser, si) =>
      ser.values.forEach((v, i) => {
        if (v === null || ser.hidden) return;
        const bh = (rowH * 0.7) / c.series.length;
        const x1 = left + ((v - p.min) / p.span) * (right - left);
        out.push(`<rect x="${n2(Math.min(zero, x1))}" y="${n2(top + rowH * i + rowH * 0.15 + bh * si)}" width="${n2(Math.abs(x1 - zero))}" height="${n2(bh)}" fill="${color(si)}"/>`);
      }),
    );
  } else {
    // Columns first (clustered or stacked), then lines and areas over them.
    const columns = c.series.map((ser, si) => ({ ser, si })).filter(({ ser }) => kindOf(ser) === "column");
    const run = Array.from({ length: cats }, () => ({ pos: 0, neg: 0 }));
    columns.forEach(({ ser, si }, ci) =>
      ser.values.forEach((raw, i) => {
        if (raw === null) return;
        const v = stacked && !ser.secondary ? scaled(raw, i) : raw;
        let y0 = 0;
        if (stacked && !ser.secondary) {
          const r = run[i]!;
          y0 = v >= 0 ? r.pos : r.neg;
          if (v >= 0) r.pos += v;
          else r.neg += v;
        }
        const bw = stacked ? slot * 0.6 : (slot * 0.7) / columns.length;
        const x = stacked ? left + slot * i + slot * 0.2 : left + slot * i + slot * 0.15 + bw * ci;
        const a = yOf(y0, ser.secondary);
        const b = yOf(y0 + v, ser.secondary);
        if (!ser.hidden) out.push(`<rect x="${n2(x)}" y="${n2(Math.min(a, b))}" width="${n2(bw)}" height="${n2(Math.abs(a - b))}" fill="${color(si)}"/>`);
      }),
    );
    c.series.forEach((ser, si) => {
      const k = kindOf(ser);
      if (k === "column" || ser.hidden) return;
      const pts = ser.values.map((v, i) => (v === null ? null : `${n2(left + slot * (i + 0.5))},${n2(yOf(v, ser.secondary))}`)).filter(Boolean);
      out.push(`<polyline points="${pts.join(" ")}" fill="none" stroke="${color(si)}" stroke-width="2.25"/>`);
    });
  }
  if (legend) {
    let x = left;
    legendSeries.forEach(({ ser, si }) => {
      out.push(`<rect x="${n2(x)}" y="${n2(s.y + s.h - font - 2)}" width="${n2(font)}" height="${n2(font)}" fill="${color(si)}"/><text x="${n2(x + font + 4)}" y="${n2(s.y + s.h - 4)}" font-size="${n2(font)}" fill="#374151">${esc(ser.name)}</text>`);
      x += font * 2 + ser.name.length * font * 0.55 + 12;
    });
  }
  return out.join("");
}

const b64 = (bytes: Uint8Array) => Buffer.from(bytes).toString("base64");

/** One slide as an SVG document in points (the slide's own coordinates). */
export function slideSvg(deck: DeckModel, slide: DeckSlide): string {
  const parts = [`<rect width="${n2(deck.widthPt)}" height="${n2(deck.heightPt)}" fill="${hex(slide.background, "FFFFFF")}"/>`];
  for (const s of slide.shapes) {
    if (s.w < 0) continue;
    if (s.kind === "picture") {
      parts.push(s.image ? `<image x="${n2(s.x)}" y="${n2(s.y)}" width="${n2(s.w)}" height="${n2(s.h)}" preserveAspectRatio="xMidYMid meet" href="data:${s.image.mediaType};base64,${b64(s.image.bytes)}"/>` : `<rect x="${n2(s.x)}" y="${n2(s.y)}" width="${n2(s.w)}" height="${n2(s.h)}" fill="#E5E7EB"/>`);
      continue;
    }
    if (s.kind === "table") {
      parts.push(table(s));
      continue;
    }
    if (s.kind === "chart") {
      parts.push(chartSvg(s));
      continue;
    }
    parts.push(geometry(s));
    if (s.paras.some((p) => p.text.trim())) parts.push(textLines(s.paras, s.x + s.insets.l, s.y + s.insets.t, s.w - s.insets.l - s.insets.r, s.anchor, s.h - s.insets.t - s.insets.b));
  }
  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${n2(deck.widthPt)} ${n2(deck.heightPt)}" width="${n2(deck.widthPt)}" height="${n2(deck.heightPt)}" font-family="Roboto, Arial, sans-serif">${parts.join("")}</svg>`;
}

// ---------------------------------------------------------------- rasterising

/** WOFF 1.0 to the TrueType/OpenType font inside it (resvg reads only those). */
export function woffToSfnt(woff: Uint8Array): Uint8Array {
  const v = new DataView(woff.buffer, woff.byteOffset, woff.byteLength);
  if (v.getUint32(0) !== 0x774f4646) throw new Error("not a WOFF font");
  const num = v.getUint16(12);
  const tables = Array.from({ length: num }, (_, i) => {
    const o = 44 + i * 20;
    return { tag: v.getUint32(o), offset: v.getUint32(o + 4), comp: v.getUint32(o + 8), orig: v.getUint32(o + 12), sum: v.getUint32(o + 16) };
  });
  const data = tables.map((t) => {
    const raw = woff.subarray(t.offset, t.offset + t.comp);
    return t.comp < t.orig ? new Uint8Array(inflateSync(raw)) : raw;
  });
  const header = 12 + 16 * num;
  const size = data.reduce((a, d) => a + ((d.length + 3) & ~3), header);
  const out = new Uint8Array(size);
  const w = new DataView(out.buffer);
  const pow = 2 ** Math.floor(Math.log2(num));
  w.setUint32(0, v.getUint32(4));
  w.setUint16(4, num);
  w.setUint16(6, pow * 16);
  w.setUint16(8, Math.log2(pow));
  w.setUint16(10, num * 16 - pow * 16);
  let at = header;
  tables.forEach((t, i) => {
    w.setUint32(12 + i * 16, t.tag);
    w.setUint32(16 + i * 16, t.sum);
    w.setUint32(20 + i * 16, at);
    w.setUint32(24 + i * 16, data[i]!.length);
    out.set(data[i]!, at);
    at += (data[i]!.length + 3) & ~3;
  });
  return out;
}

interface Rasteriser {
  name: "resvg-wasm" | "resvg-native";
  render(svg: string, width: number): Uint8Array;
}

let loading: Promise<Rasteriser> | undefined;

/** Loads resvg once: the native binding when it is installed, else the WebAssembly build (lazy, about 2.5 MB). */
export function loadRasteriser(): Promise<Rasteriser> {
  loading ??= (async () => {
    const require = createRequire(import.meta.url);
    const fontDir = require.resolve("roboto-fontface/package.json").replace(/package\.json$/, "fonts/roboto/");
    const fontBuffers = await Promise.all(["Roboto-Regular.woff", "Roboto-Bold.woff"].map(async (f) => woffToSfnt(new Uint8Array(await readFile(fontDir + f)))));
    const font = { fontBuffers, defaultFontFamily: "Roboto", sansSerifFamily: "Roboto", loadSystemFonts: false };
    try {
      const nativeName = "@resvg/resvg-js";
      const native = (await import(nativeName)) as { Resvg: new (svg: string, o: unknown) => { render(): { asPng(): Uint8Array } } };
      return { name: "resvg-native", render: (svg, width) => new Uint8Array(new native.Resvg(svg, { fitTo: { mode: "width", value: width }, font }).render().asPng()) };
    } catch {
      const wasm = await import("@resvg/resvg-wasm");
      await wasm.initWasm(await readFile(require.resolve("@resvg/resvg-wasm/index_bg.wasm")));
      return { name: "resvg-wasm", render: (svg, width) => new wasm.Resvg(svg, { fitTo: { mode: "width", value: width }, font }).render().asPng() };
    }
  })();
  loading.catch(() => (loading = undefined));
  return loading;
}

/** Draws the chosen slides (1-based) as PNGs within the byte budget, shrinking once before dropping slides. */
export async function drawDeck(deck: DeckModel, opts: { pages: number[]; width: number; maxBytes: number }): Promise<PreviewImage[] & { rasteriser?: string; msPerSlide?: number }> {
  const r = await loadRasteriser();
  const slides = opts.pages.map((p) => deck.slides[p - 1]).filter((s): s is DeckSlide => Boolean(s));
  const svgs = slides.map((s) => slideSvg(deck, s));
  let images: PreviewImage[] = [];
  const t0 = Date.now();
  for (let width = opts.width; width >= 300; width = Math.round(width * 0.7)) {
    images = svgs.map((svg, i) => ({ page: slides[i]!.n, png: r.render(svg, width), width, height: Math.round((width * deck.heightPt) / deck.widthPt) }));
    if (images.reduce((a, x) => a + x.png.length, 0) <= opts.maxBytes) break;
  }
  const ms = Date.now() - t0;
  while (images.reduce((a, x) => a + x.png.length, 0) > opts.maxBytes) images.pop();
  return Object.assign(images, { rasteriser: r.name, msPerSlide: svgs.length ? Math.round(ms / svgs.length) : 0 });
}

/** An SVG document as a PNG `width` pixels wide (resvg, Roboto for text). For image fallbacks. */
export async function rasteriseSvg(svg: string, width: number): Promise<Uint8Array> {
  return (await loadRasteriser()).render(svg, Math.max(1, Math.round(width)));
}

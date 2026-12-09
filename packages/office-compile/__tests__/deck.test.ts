import { deflateSync } from "node:zlib";
import { detachedPieLegends, findOfficeTools, validatePackage } from "@vatsonai/office-render";
import { type DeckSpecInput, EXAMPLE_DECK_SPEC, parseDeckSpec } from "@vatsonai/office-spec";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { barAxisMin, buildDeck, compileDeck, containBox, contrastRatio, figureWidth, imageSize, lineAxisMin, roundChartBox, tableColumns, textWidth, timelineLineY, timelineTitlePt, wrappedLines } from "../src";

const tools = findOfficeTools();
const withLibreOffice = it.skipIf(!tools);

async function parts(bytes: Uint8Array) {
  const zip = await JSZip.loadAsync(bytes);
  const names = Object.keys(zip.files).filter((n) => !zip.files[n].dir);
  const read = async (p: string) => (await zip.file(p)?.async("string")) ?? "";
  const slides = names.filter((n) => /^ppt\/slides\/slide\d+\.xml$/.test(n)).sort((a, b) => slideNo(a) - slideNo(b));
  return { names, read, slides };
}
const slideNo = (n: string) => Number(/(\d+)\.xml$/.exec(n)![1]);

async function compile(input: DeckSpecInput, opts?: Parameters<typeof compileDeck>[1]) {
  const parsed = parseDeckSpec(input);
  if (!parsed.ok) throw new Error(JSON.stringify(parsed.issues));
  return compileDeck(parsed.spec, opts);
}

/** Solid-colour RGB PNG of the given size. */
function png(width: number, height: number): Uint8Array {
  const crcTable = Array.from({ length: 256 }, (_, n) => {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    return c >>> 0;
  });
  const crc = (buf: Buffer) => {
    let c = 0xffffffff;
    for (const b of buf) c = crcTable[(c ^ b) & 0xff] ^ (c >>> 8);
    return (c ^ 0xffffffff) >>> 0;
  };
  const chunk = (type: string, data: Buffer) => {
    const len = Buffer.alloc(4);
    len.writeUInt32BE(data.length);
    const body = Buffer.concat([Buffer.from(type, "ascii"), data]);
    const sum = Buffer.alloc(4);
    sum.writeUInt32BE(crc(body));
    return Buffer.concat([len, body, sum]);
  };
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(width, 0);
  ihdr.writeUInt32BE(height, 4);
  ihdr.set([8, 2, 0, 0, 0], 8);
  const row = Buffer.concat([Buffer.from([0]), Buffer.alloc(width * 3, 0x40)]);
  const raw = Buffer.concat(Array.from({ length: height }, () => row));
  return new Uint8Array(
    Buffer.concat([
      Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
      chunk("IHDR", ihdr),
      chunk("IDAT", deflateSync(raw)),
      chunk("IEND", Buffer.alloc(0)),
    ]),
  );
}
const dataUri = (bytes: Uint8Array) => `data:image/png;base64,${Buffer.from(bytes).toString("base64")}`;

describe("golden: EXAMPLE_DECK_SPEC", () => {
  withLibreOffice("builds a clean package that renders one page per slide", async () => {
    const r = await buildDeck(EXAMPLE_DECK_SPEC, {
      dpi: 30,
      resolveImage: async () => ({ dataUri: dataUri(png(160, 90)) }),
    });
    expect(r.ok).toBe(true);
    if (!r.ok) return;
    expect(r.package.issues).toEqual([]);
    expect(r.slides).toHaveLength(10);
    expect(r.feedback).toBe("");
  }, 120_000);

  it("writes placeholders, notes, a native chart and the deck language", async () => {
    const { bytes, issues } = await compile(EXAMPLE_DECK_SPEC);
    // Only the unresolved asset image is reported; every text fits.
    expect(issues.map((i) => i.path)).toEqual(["slides[7].image.src"]);
    expect((await validatePackage(bytes, "pptx")).issues).toEqual([]);

    const { names, read, slides } = await parts(bytes);
    expect(slides).toHaveLength(10);
    const xml = await Promise.all(slides.map(read));

    // Every slide but the section dividers puts its title in a title placeholder (outline view, screen readers):
    // content slides in the content master's, the title and closing slides in the cover master's.
    const titled = xml.filter((x) => /<p:ph idx="\d+" type="title"\/>/.test(x)).length;
    expect(titled).toBe(9);
    // Every run and paragraph end carries the deck language; nothing else appears.
    const langs = xml.flatMap((x) => [...x.matchAll(/<a:(?:rPr|endParaRPr)\b[^>]*>/g)].map((m) => /lang="([^"]+)"/.exec(m[0])?.[1]));
    expect(langs.length).toBeGreaterThan(40);
    expect(new Set(langs)).toEqual(new Set(["en-US"]));
    expect(xml[0]).toContain("Quarterly business review");

    // Numbers in tables are formatted for the locale; totals row emphasised.
    expect(xml[4]).toContain("<a:t>113.7</a:t>");

    const notes = names.filter((n) => /^ppt\/notesSlides\/notesSlide\d+\.xml$/.test(n));
    const notesText = (await Promise.all(notes.map(read))).join("");
    expect(notesText).toContain("Welcome, agenda.");

    const charts = names.filter((n) => /^ppt\/charts\/chart\d+\.xml$/.test(n));
    expect(charts).toHaveLength(1);
    const chart = await read(charts[0]);
    expect(chart).toContain('<c:date1904 val="0"/><c:lang val="en-US"/><c:roundedCorners val="0"/>');
    expect(chart).toContain('<c:barDir val="col"/>');
    expect(chart).toContain("0F766E");
    expect(names.some((n) => n.startsWith("ppt/embeddings/") && n.endsWith(".xlsx"))).toBe(true);

    const core = await read("docProps/core.xml");
    expect(core).toContain("<dc:title>Quarterly business review</dc:title>");
    // No tool or generator name in the document properties.
    expect(core).toContain("<dc:creator></dc:creator>");
    expect(core).not.toMatch(/pptxgen|generated/i);
  });

  it("tags every part with the deck language, masters and notes master included", async () => {
    // pptxgenjs writes en-US into the master default style, a layout title and the notes master.
    const { bytes } = await compile({ ...EXAMPLE_DECK_SPEC, lang: "cs-CZ" });
    const { names, read } = await parts(bytes);
    const tags: string[] = [];
    for (const name of names.filter((n) => n.endsWith(".xml"))) {
      for (const m of (await read(name)).matchAll(/(?<![:\w])lang="([^"]*)"|<c:lang\s+val="([^"]*)"/g)) tags.push(`${name}:${m[1] ?? m[2]}`);
    }
    expect(tags.some((t) => t.startsWith("ppt/notesMasters/"))).toBe(true);
    expect(tags.some((t) => t.startsWith("ppt/slideMasters/"))).toBe(true);
    expect(tags.filter((t) => !t.endsWith(":cs-CZ"))).toEqual([]);
  });
});

describe("text-fit guard", () => {
  const deck = (bullets: string[]): DeckSpecInput => ({
    title: "Teszt",
    slides: [{ kind: "bullets", title: "Pontok", bullets }],
  });

  it("keeps the top size when the bullets fit", async () => {
    const { bytes, issues } = await compile(deck(["Rövid pont", "Még egy rövid pont"]));
    expect(issues).toEqual([]);
    const { read, slides } = await parts(bytes);
    expect(await read(slides[0])).toContain('sz="2200"');
  });

  it("steps down the ladder before the text overflows", async () => {
    const long = "Az árbevétel a harmadik negyedévben minden régióban nőtt, a vidéki értékesítési pontok gyorsabban, mint a fővárosiak";
    const { bytes, issues } = await compile(deck(Array.from({ length: 7 }, () => long)));
    expect(issues).toEqual([]);
    const { read, slides } = await parts(bytes);
    const xml = await read(slides[0]);
    expect(xml).not.toContain('sz="2200"');
    expect(xml).toMatch(/sz="(2000|1800|1600)"/);
  });

  it("reports overflow when even the smallest size does not fit", async () => {
    const long = "Nagyon hosszú pont, amely sok szóból áll és nem fér el a dián akkor sem, ha a betűméretet a legkisebbre csökkentjük, ezért szét kell vágni.";
    const { issues } = await compile(deck(Array.from({ length: 10 }, () => long)));
    expect(issues).toHaveLength(1);
    expect(issues[0].path).toBe("slides[0].bullets");
    expect(issues[0].message).toMatch(/overflow/);
  });

  it("wraps words greedily", () => {
    // 4 in at 18 pt: 34 characters per line.
    expect(wrappedLines("rövid", 4, 18)).toBe(1);
    expect(wrappedLines("a".repeat(70), 4, 18)).toBe(3);
    expect(wrappedLines("negyven karakter hosszú mondat itt van most", 4, 18)).toBe(2);
  });

  it("counts figures, capitals and bold at their own width", () => {
    // 32 and 30 characters fit 34 by count, not by width: dates and capitals set wider.
    expect(wrappedLines("2026-03-31 2026-04-02 2026-07-01", 4, 18)).toBe(2);
    expect(wrappedLines("ÁFA NAV KATA SZJA ÁFA NAV KATA", 4, 18)).toBe(2);
    // Bold takes ~8% more: one line regular, two in bold.
    expect(wrappedLines("2026-03-31 2026-04-02 abcdefg", 4, 18)).toBe(1);
    expect(wrappedLines("2026-03-31 2026-04-02 abcdefg", 4, 18, true)).toBe(2);
  });

  it("sizes a content-slide title so a second line stays above the title rule, and warns past two lines", async () => {
    // LibreOffice ignores the placeholder's shrink-on-overflow: two bold lines at 28 pt need
    // ~0.93 in of the 0.9 in title box and the second line ran through the master's title rule.
    const long = "A negyedéves árbevétel alakulása és a költségek megoszlása részlegenként a 2026-os évben";
    const huge = "ÁFA BEFIZETÉSEK 2026-2027 NAV SZERINT Q1-Q4 ÖSSZESÍTVE ÉS VÁRHATÓ BEVALLÁSI KÖTELEZETTSÉGEK TÁRSASÁGONKÉNT RÉSZLETESEN";
    const { bytes, issues } = await compile({
      title: "Címek",
      aspect: "4:3",
      slides: [
        { kind: "bullets", title: "Rövid cím", bullets: ["a"] },
        { kind: "bullets", title: long, bullets: ["a"] },
        { kind: "bullets", title: huge, bullets: ["a"] },
      ],
    });
    const { read, slides } = await parts(bytes);
    const titleSize = async (i: number) => {
      const sp = (await read(slides[i])).split("<p:sp>").slice(1).find((x) => x.includes('type="title"'))!;
      return Number(/<a:r><a:rPr[^>]*\ssz="(\d+)"/.exec(sp)![1]) / 100;
    };
    expect(await titleSize(0)).toBe(32);
    const longPt = await titleSize(1);
    expect(longPt).toBeLessThan(32);
    // Two lines at the chosen size fit the 0.9 in box.
    expect((2 * longPt * 1.2) / 72).toBeLessThanOrEqual(0.9);
    expect(issues.map((x) => x.path)).toEqual(["slides[2].title"]);
  });

  it("sets timeline step titles at one size where no word breaks, with room for two-line labels", async () => {
    // Six steps at 18 pt: LibreOffice broke 'Előlegrendsze|r' mid-word, and every
    // two-line label ('2026. november 30.') warned against a box one line high.
    const steps = [
      { label: "2026. november 30.", title: "Előlegrendszer bevezetése" },
      { label: "2027. január-március", title: "Energia" },
      { label: "Q2", title: "Szeged" },
      { label: "2027. második félév", title: "Debrecen" },
      { label: "2028. ELSŐ NEGYEDÉV", title: "Export" },
      { label: "2028", title: "Zárás" },
    ];
    const { bytes, issues } = await compile({
      title: "Ütemterv",
      slides: [
        { kind: "timeline", title: "Rövid", steps: steps.slice(2, 4) },
        { kind: "timeline", title: "Hat lépés", steps },
        { kind: "timeline", title: "Túl hosszú", steps: [...steps.slice(1), { label: "Q4", title: "Ingatlanfejlesztésiprojekt" }] },
      ],
    });
    const { read, slides } = await parts(bytes);
    const sizeOf = async (i: number, text: string) => {
      const sp = (await read(slides[i])).split("<p:sp>").slice(1).find((x) => x.includes(`>${text}<`))!;
      return Number(/<a:rPr[^>]*\ssz="(\d+)"/.exec(sp)![1]) / 100;
    };
    expect(await sizeOf(0, "Szeged")).toBe(18);
    const pt = await sizeOf(1, "Előlegrendszer bevezetése");
    expect(pt).toBeLessThan(18);
    // One size for every step on the slide.
    expect(await sizeOf(1, "Zárás")).toBe(pt);
    const column = (13.333 - 1.2) / 6 - 0.25;
    expect(textWidth("Előlegrendszer", pt) * 1.08).toBeLessThanOrEqual(column);
    expect(timelineTitlePt(["Előlegrendszer"], column)).toBe(pt);
    // Two-line labels fit; only the unbreakable title warns.
    expect(issues.map((x) => x.path)).toEqual(["slides[2].steps"]);
  });

  it("centres a short timeline in the body area instead of hanging it under the title", async () => {
    // Body area 1.55..6.75 in. Group: 0.3 + label above the line, 0.45 + title + body below.
    const y = timelineLineY(1.55, 6.75, { labelH: 0.25, titleH: 0.35, bodyH: 0.25 });
    const top = y - 0.3 - 0.25 - 1.55;
    const bottom = 6.75 - (y + 0.45 + 0.35 + 0.25);
    expect(Math.abs(top - bottom)).toBeLessThan(0.01);
    // A tall group never pushes the label boxes above the body area.
    expect(timelineLineY(1.55, 6.75, { labelH: 0.5, titleH: 0.6, bodyH: 4 })).toBeCloseTo(1.55 + 0.8);

    const steps = [
      { label: "1. hét", title: "Hozzáférések", body: "NAV Online Számla és bank" },
      { label: "2-3. hét", title: "Nyitás", body: "Főkönyvi kivonat átvétele" },
      { label: "6. hét", title: "Éles", body: "Első havi jelentés" },
    ];
    const { bytes } = await compile({ title: "Ütemterv", slides: [{ kind: "timeline", title: "Átállás", steps }] });
    const { read, slides } = await parts(bytes);
    const line = (await read(slides[0])).split(/<p:(?:sp|cxnSp)>/).find((x) => x.includes('prst="line"'))!;
    const lineIn = Number(/<a:off x="\d+" y="(\d+)"/.exec(line)![1]) / 914_400;
    // Pinned at bodyY + 1.2 = 2.75 in before; centred, a one-line group sits near mid-slide.
    expect(lineIn).toBeGreaterThan(3.3);
  });

  it("gives every shape its own id on a six-step timeline with bodies", async () => {
    // 6 x (dot, label, title, body) + title + line reaches the engine's hardcoded
    // slide-number id 25: the package had a duplicate shape id (layout-stress brief).
    const steps = Array.from({ length: 6 }, (_, i) => ({ label: `${i + 1}. hét`, title: `Lépés ${i + 1}`, body: "Rövid leírás" }));
    const { bytes } = await compile({ title: "Ütemterv", slides: [{ kind: "timeline", title: "Hat lépés", steps }] });
    expect((await validatePackage(bytes, "pptx")).issues).toEqual([]);
    const { read, slides } = await parts(bytes);
    const ids = [...(await read(slides[0])).matchAll(/<p:cNvPr\b[^>]*?\bid="(\d+)"/g)].map((m) => m[1]);
    expect(ids.length).toBeGreaterThan(25);
    expect(new Set(ids).size).toBe(ids.length);
  });

  it("steps an all-caps cover title down until it is two lines, so the subtitle stays below it", async () => {
    // At 40 pt LibreOffice set this title on three lines while the old estimate said two,
    // and the subtitle (placed by the estimate) sat on the third line.
    const title = "NAV ONLINE SZÁMLA 2026 ÉS ÁFA BEVALLÁS ÖSSZESÍTŐ JELENTÉS IV. NEGYEDÉV";
    const { bytes, issues } = await compile({ title: "Borító", slides: [{ kind: "title", title, subtitle: "Alcím" }] });
    expect(issues).toEqual([]);
    const { read, slides } = await parts(bytes);
    const xml = await read(slides[0]);
    const shapes = xml.split("<p:sp>").slice(1);
    const titleShape = shapes.find((sp) => sp.includes("NAV ONLINE"))!;
    const subShape = shapes.find((sp) => sp.includes("Alcím"))!;
    const sz = Number(/<a:rPr[^>]*\ssz="(\d+)"/.exec(titleShape)![1]) / 100;
    expect(sz).toBeLessThan(40);
    const y = (sp: string) => Number(/<a:off x="\d+" y="(\d+)"/.exec(sp)![1]) / 914400;
    // Two lines at the chosen size, plus the 0.3 in gap.
    expect(y(subShape) - y(titleShape)).toBeGreaterThanOrEqual((2 * sz * 1.2) / 72 + 0.3 - 0.01);
    expect(y(subShape) - y(titleShape)).toBeLessThan((3 * sz * 1.2) / 72);
  });
});

describe("images", () => {
  it("embeds a data URI image contain-fitted with its alt text", async () => {
    const { bytes, issues } = await compile({
      title: "Kép",
      slides: [
        {
          kind: "imageText",
          title: "Raktár",
          image: { src: dataUri(png(400, 100)), alt: "Széles panorámakép" },
          body: "Szöveg a kép mellett.",
        },
      ],
    });
    expect(issues).toEqual([]);
    const { names, read, slides } = await parts(bytes);
    expect(names.some((n) => /^ppt\/media\/.+\.png$/.test(n))).toBe(true);
    const xml = await read(slides[0]);
    expect(xml).toContain('descr="Széles panorámakép"');
    const ext = /<p:pic>[\s\S]*?<a:ext cx="(\d+)" cy="(\d+)"/.exec(xml)!;
    expect(Number(ext[1]) / Number(ext[2])).toBeCloseTo(4, 1);
  });

  it("draws a labelled frame and warns when an image cannot be resolved", async () => {
    const { bytes, issues } = await compile(
      {
        title: "Kép",
        slides: [{ kind: "imageText", title: "Raktár", image: { src: "asset:nincs", alt: "Hiányzó kép" }, body: "Szöveg." }],
      },
      { resolveImage: async () => null },
    );
    expect(issues.map((i) => i.path)).toEqual(["slides[0].image.src"]);
    const { names, read, slides } = await parts(bytes);
    expect(names.some((n) => n.startsWith("ppt/media/"))).toBe(false);
    expect(await read(slides[0])).toContain("Hiányzó kép");
  });

  it("sniffs PNG sizes and fits boxes", () => {
    expect(imageSize(png(37, 11))).toEqual({ width: 37, height: 11 });
    expect(imageSize(new Uint8Array([1, 2, 3]))).toBeNull();
    expect(containBox({ width: 200, height: 100 }, { x: 0, y: 0, w: 4, h: 4 })).toEqual({ x: 0, y: 1, w: 4, h: 2 });
  });
});

describe("deck options", () => {
  it("honours 4:3 and warns about low-contrast themes", async () => {
    const { bytes, issues } = await compile({
      title: "Régi vetítő",
      aspect: "4:3",
      theme: { colors: { ink: "9CA3AF", paper: "FFFFFF" } },
      slides: [{ kind: "title", title: "Régi vetítő" }],
    });
    expect(issues.map((i) => i.path)).toEqual(["theme.colors"]);
    expect(contrastRatio("9CA3AF", "FFFFFF")).toBeLessThan(4.5);
    const { read } = await parts(bytes);
    expect(await read("ppt/presentation.xml")).toMatch(/<p:sldSz cx="9144000" cy="6858000"/);
  });

  it("rejects a spec that cannot compile with feedback for the model", async () => {
    const r = await buildDeck(
      { title: "Hibás", slides: [{ kind: "table", title: "T", columns: ["A", "B"], rows: [["csak egy"]] }] },
      { render: "never" },
    );
    expect(r.ok).toBe(false);
    if (r.ok) return;
    expect(r.stage).toBe("spec");
    expect(r.feedback).toContain("ERROR slides[0].rows[0]");
  });

  it("maps every chart type to a native chart", async () => {
    const types = ["column", "bar", "line", "area", "pie", "doughnut"] as const;
    const { bytes } = await compile({
      title: "Diagramok",
      slides: types.map((type) => ({
        kind: "chart" as const,
        title: type,
        chart: { type, categories: ["A", "B", "C"], series: [{ name: "S", values: [1, 2, 3] }] },
      })),
    });
    const { names, read } = await parts(bytes);
    const charts = names.filter((n) => /^ppt\/charts\/chart\d+\.xml$/.test(n));
    const xml = (await Promise.all(charts.map(read))).join("");
    for (const el of ["c:barChart", "c:lineChart", "c:areaChart", "c:pieChart", "c:doughnutChart"]) {
      expect(xml).toContain(`<${el}>`);
    }
    expect(xml).toContain('<c:barDir val="bar"/>');
  });

  it("labels pie and doughnut slices with their percentage, not the value format (which shows a share as 0 or 1)", async () => {
    const { bytes } = await compile({
      title: "Budget split",
      slides: (["pie", "doughnut"] as const).map((type) => ({
        kind: "chart" as const,
        title: type,
        chart: { type, categories: ["Social", "Sampling", "Posters"], series: [{ name: "Budget", values: [54000, 36000, 18000] }], numFmt: "#,##0" },
      })),
    });
    const { names, read } = await parts(bytes);
    const charts = names.filter((n) => /^ppt\/charts\/chart\d+\.xml$/.test(n));
    expect(charts).toHaveLength(2);
    for (const chart of charts) {
      const labels = /<c:dLbls>[\s\S]*?<\/c:dLbls>/.exec(await read(chart))![0];
      expect(labels).toContain('<c:showPercent val="1"/>');
      expect([...labels.matchAll(/formatCode="([^"]*)"/g)].map((m) => m[1]).filter((f) => f !== "0%"), chart).toEqual([]);
    }
  });

  it("names the body font for every bullet character, so LibreOffice does not draw the dot from its symbol font", async () => {
    const { bytes } = await compile({
      title: "Bullets",
      theme: { bodyFont: "Verdana" },
      slides: [
        { kind: "bullets", title: "List", bullets: ["One", { text: "Nested", level: 1 }, "Two"] },
        { kind: "twoColumn", title: "Columns", left: { bullets: ["Left", "Left two"] }, right: { bullets: ["Right", "Right two"] } },
      ],
    });
    const { names, read } = await parts(bytes);
    let bullets = 0;
    for (const slide of names.filter((n) => /^ppt\/slides\/slide\d+\.xml$/.test(n))) {
      const xml = await read(slide);
      const chars = xml.match(/<a:buChar\b/g) ?? [];
      bullets += chars.length;
      expect(xml.match(/<a:buFont typeface="Verdana"\/><a:buChar\b/g) ?? [], slide).toHaveLength(chars.length);
    }
    expect(bullets).toBe(7);
  });

  it("sets every chart typeface to the body font, including the engine's Arial pie labels", async () => {
    const types = ["column", "bar", "line", "area", "pie", "doughnut"] as const;
    const { bytes } = await compile({
      title: "Diagramok",
      theme: { headFont: "Georgia", bodyFont: "Verdana" },
      slides: types.map((type) => ({
        kind: "chart" as const,
        title: type,
        chart: { type, categories: ["A", "B", "C"], series: [{ name: "S", values: [1, 2, 3] }] },
      })),
    });
    const { names, read } = await parts(bytes);
    const charts = names.filter((n) => /^ppt\/charts\/chart\d+\.xml$/.test(n));
    expect(charts).toHaveLength(types.length);
    for (const chart of charts) {
      const faces = [...(await read(chart)).matchAll(/typeface="([^"]*)"/g)].map((m) => m[1]);
      expect(faces.length).toBeGreaterThan(0);
      expect(new Set(faces), chart).toEqual(new Set(["Verdana"]));
    }
  });

  it("sets each stat on a tinted card and stacks no accent bar under the title rule", async () => {
    const { bytes } = await compile({
      title: "Számok",
      slides: [
        {
          kind: "stat",
          title: "Negyedév számokban",
          stats: [
            { value: "42%", caption: "Növekedés" },
            { value: "1,2 Mrd Ft", caption: "Árbevétel" },
            { value: "18", caption: "Új ügyfél" },
          ],
        },
      ],
    });
    const { read, slides } = await parts(bytes);
    const xml = await read(slides[0]);
    const fills = [...xml.matchAll(/<p:spPr>([\s\S]*?)<\/p:spPr>/g)].flatMap((m) =>
      [...m[1].matchAll(/<a:solidFill><a:srgbClr val="([0-9A-F]{6})"/g)].map((f) => f[1]),
    );
    expect(fills).not.toContain("1F3A5F");
    expect(fills).not.toContain("C2410C");
    expect(xml.match(/prst="line"/g)).toBeNull();
    // One tinted card per figure (the accent mixed 90% toward the paper).
    expect(fills.filter((f) => f === "E9EBEF")).toHaveLength(6); // fill + outline per card
  });

  it("sizes stat values by their card width and centres the cards", async () => {
    const values = ["WWW 2026", "42"];
    const { bytes, issues } = await compile({
      title: "Számok",
      slides: [{ kind: "stat", title: "Két szám", stats: [{ value: values[0], caption: "Rövid felirat" }, { value: values[1], caption: "Új ügyfél" }] }],
    });
    expect(issues).toEqual([]);
    const { read, slides } = await parts(bytes);
    const xml = await read(slides[0]);
    const emu = (v: string) => Number(v) / 914400;
    const shapes = [...xml.matchAll(/<p:sp>([\s\S]*?)<\/p:sp>/g)].map((m) => m[1]);
    const valueShape = shapes.find((sp) => sp.includes(`<a:t>${values[0]}</a:t>`))!;
    const pt = Number(/sz="(\d+)"/.exec(valueShape)![1]) / 100;
    const boxW = emu(/<a:ext cx="(\d+)"/.exec(valueShape)![1]);
    // The widest value fits its card's inner box on one line (bold ~8% over figureWidth).
    expect(figureWidth(values[0], pt) * 1.08).toBeLessThanOrEqual(boxW);
    // The cards are centred in the body area (1.55..6.75 in).
    const line = shapes.find((sp) => sp.includes('<a:srgbClr val="E9EBEF"'))!;
    const y = emu(/<a:off x="\d+" y="(\d+)"/.exec(line)![1]);
    const h = emu(/<a:ext cx="\d+" cy="(\d+)"/.exec(line)![1]);
    expect(Math.abs(y + h / 2 - (1.55 + 6.75) / 2)).toBeLessThan(0.05);

    // A value too wide for its column at the smallest size is reported, not left to wrap into the title.
    const wide = await compile({
      title: "Számok",
      slides: [{ kind: "stat", title: "Sok szám", stats: ["A", "B", "C", "D"].map((k) => ({ value: `${k}BCDEFGHIJKLMNOP`, caption: "x" })) }],
    });
    expect(wide.issues.map((i) => i.path)).toContain("slides[0].stats");
  });

  it("does not warn on four figures with units that fit their boxes (sk deck)", async () => {
    // LO sets "1,24 mil. €" at 36 pt on one line, 2.36 in of a 2.7 in box: spaces and punctuation
    // are 0.278 em in Arial, and the 0.3 in gutter is clearance, not part of the fit.
    const values = ["18,6 mil. €", "1,24 mil. €", "6,7 %", "212"];
    const { issues } = await compile({
      title: "Čísla",
      slides: [{ kind: "stat", title: "Rok 2026 v číslach", stats: values.map((value) => ({ value, caption: "popis" })) }],
    });
    expect(issues.filter((i) => i.path === "slides[0].stats")).toEqual([]);
    expect(figureWidth("1,24 mil. €", 36)).toBeCloseTo((4.64 * 36) / 72, 2);
  });

  it("sizes table columns so dates and names never break, and only a wrapped row grows", async () => {
    const dates = ["2026-11-30", "2026-12-15", "2027-01-10", "2027-02-01"];
    const rows = [
      ["Munkaerőhiány a logisztikában, főleg a győri raktárban a novemberi csúcs idején", "Kiss Anna", dates[0]],
      ["Késő fizetés", "Nagy Béla", dates[1]],
      ["Árfolyam", "Kovács Péter", dates[2]],
      ["IT leállás", "Szabó Dóra", dates[3]],
    ];
    const { bytes } = await compile({
      title: "Kockázatok",
      slides: [{ kind: "table", title: "Kockázatok és felelősök", columns: ["Kockázat", "Felelős", "Határidő"], rows }],
    });
    const { read, slides } = await parts(bytes);
    const xml = await read(slides[0]);
    const pt = Number(/<a:tbl>[\s\S]*?sz="(\d+)"/.exec(xml)![1]) / 100;
    const grid = [...xml.matchAll(/<a:gridCol w="(\d+)"/g)].map((m) => Number(m[1]) / 914400);
    // Name and date columns hold their whole text on one line (cell margins 0.2 in).
    expect(grid[1] - 0.2).toBeGreaterThanOrEqual(textWidth("Kovács Péter", pt));
    expect(grid[2] - 0.2).toBeGreaterThanOrEqual(textWidth(dates[0], pt));
    // Rows: header + three one-liners share one height; only the long row is taller.
    const heights = [...xml.matchAll(/<a:tr h="(\d+)"/g)].map((m) => Number(m[1]));
    expect(heights).toHaveLength(5);
    expect(new Set([heights[0], heights[2], heights[3], heights[4]]).size).toBe(1);
    expect(heights[1]).toBeGreaterThan(heights[0]);

    // A column never goes below its longest word while the words fit at all.
    const cw = tableColumns(["A", "B"], [["x ".repeat(200), "Kovács"]], 6, 18);
    expect(cw.wordsFit).toBe(true);
    expect(cw.colW[1]).toBeGreaterThanOrEqual(textWidth("Kovács", 18, true));
    expect(tableColumns(["A"], [["2026-11-30 2026-11-30"]], 0.5, 18).wordsFit).toBe(false);
  });
});

describe("line chart value axis", () => {
  it("starts near the data when a 0-based axis would draw the line flat", () => {
    expect(lineAxisMin([142, 151, 158, 171, 176, 184])).toBe(120);
    expect(lineAxisMin([1.2, 1.25, null, 1.31])).toBe(1.15);
    // Data that already spans most of a 0-based axis, crosses 0, or is flat keeps Office's scale.
    expect(lineAxisMin([18, 14, 10, 8, 6, 5])).toBeUndefined();
    expect(lineAxisMin([-4, 10, 12])).toBeUndefined();
    expect(lineAxisMin([50, 50])).toBeUndefined();
    expect(lineAxisMin([7])).toBeUndefined();
  });

  it("writes the data-near minimum on line charts; bars get a 0 baseline", async () => {
    const chart = (type: "line" | "column") => ({
      kind: "chart" as const,
      title: `Zásielky ${type}`,
      chart: { type, categories: ["Q1", "Q2", "Q3", "Q4"], series: [{ name: "Zásielky", values: [142, 158, 171, 184] }] },
    });
    const { bytes } = await compile({ title: "Rozpočet", lang: "sk-SK", slides: [chart("line"), chart("column")] });
    const { names, read } = await parts(bytes);
    const xml = await Promise.all(names.filter((n) => /^ppt\/charts\/chart\d+\.xml$/.test(n)).map(read));
    const line = xml.find((x) => x.includes("<c:lineChart>"))!;
    const bar = xml.find((x) => x.includes("<c:barChart>"))!;
    expect(line).toMatch(/<c:valAx>[\s\S]*<c:min val="120"\/>/);
    expect(bar).toMatch(/<c:valAx>[\s\S]*<c:min val="0"\/>/);
  });
});

describe("bar, column and area value axis", () => {
  it("starts at 0 unless a value is negative", () => {
    expect(barAxisMin([375_000, 420_000])).toBe(0);
    expect(barAxisMin([null, 5])).toBe(0);
    expect(barAxisMin([-4, 10, 12])).toBeUndefined();
  });

  it("writes <c:min val=\"0\"/> for close values and leaves negative data to the auto scale", async () => {
    const chart = (type: "column" | "bar" | "area", values: number[]) => ({
      kind: "chart" as const,
      title: `Revenue ${type}`,
      chart: { type, categories: ["Q3 last year", "Q3 this year"], series: [{ name: "Revenue", values }] },
    });
    const { bytes } = await compile({
      title: "Results",
      lang: "en-US",
      slides: [chart("column", [375_000, 420_000]), chart("bar", [375_000, 420_000]), chart("area", [375_000, 420_000]), chart("column", [-20, 35])],
    });
    const { names, read } = await parts(bytes);
    const xml = await Promise.all(names.filter((n) => /^ppt\/charts\/chart\d+\.xml$/.test(n)).sort().map(read));
    const valAx = (x: string) => /<c:valAx>[\s\S]*?<\/c:valAx>/.exec(x)?.[0] ?? "";
    const withMin = xml.filter((x) => /<c:min val="0"\/>/.test(valAx(x)));
    expect(withMin).toHaveLength(3);
    const negative = xml.find((x) => x.includes("<c:v>-20</c:v>"))!;
    expect(valAx(negative)).not.toMatch(/<c:min /);
  });
});

describe("pie legend placement", () => {
  const cats = ["E-shopy", "Priemysel", "Maloobchod", "Ostatné"];

  it("cuts a round chart's frame to the pie plus its legend and centres it", () => {
    const box = { x: 0.6, y: 1.55, w: 12.13, h: 5.2 };
    const fit = roundChartBox(box, cats);
    expect(fit.w).toBeLessThan(8);
    expect(fit.w).toBeGreaterThan(box.h + textWidth("Maloobchod", 14));
    expect(fit.x + fit.w / 2).toBeCloseTo(box.x + box.w / 2, 6);
    expect(fit.h).toBe(box.h);
    // A long label widens the frame; a narrow box is never exceeded.
    expect(roundChartBox(box, [...cats, "Veľkoobchod a distribúcia"]).w).toBeGreaterThan(fit.w);
    expect(roundChartBox({ ...box, w: 6 }, cats).w).toBe(6);
  });

  it("keeps the legend beside the pie on a full-width chart slide; bars keep the full width", async () => {
    const { bytes } = await compile({
      title: "Rozpočet",
      lang: "sk-SK",
      slides: [
        { kind: "chart", title: "Tržby podľa segmentu", chart: { type: "pie", categories: cats, series: [{ name: "Podiel", values: [0.36, 0.31, 0.24, 0.09] }], numFmt: "0%" } },
        { kind: "chart", title: "Tržby podľa štvrťroka", chart: { type: "column", categories: cats, series: [{ name: "Tržby", values: [3, 4, 5, 6] }] } },
      ],
    });
    expect(await detachedPieLegends(bytes)).toEqual([]);
    const { read, slides } = await parts(bytes);
    const frameW = async (slide: string) => Number(/<p:graphicFrame>[\s\S]*?<a:ext cx="(\d+)"/.exec(await read(slide))![1]) / 914_400;
    expect(await frameW(slides[0]!)).toBeLessThan(8);
    expect(await frameW(slides[1]!)).toBeGreaterThan(12);
  });
});

import { validatePackage } from "@vatsonai/office-render";
import { checkDeckSpec, type DeckSpecInput, parseDeckSpec } from "@vatsonai/office-spec";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { axisFormats, buildDeck, compileDeck, deckTheme, looksLikeShares, reviewDeckSpec, tableColumns, textWidth } from "../src";
import { darkPptx } from "../../office-style/__tests__/fixtures/templates";

async function compile(input: DeckSpecInput) {
  const parsed = parseDeckSpec(input);
  if (!parsed.ok) throw new Error(JSON.stringify(parsed.issues));
  return { spec: parsed.spec, ...(await compileDeck(parsed.spec)) };
}

async function read(bytes: Uint8Array) {
  const zip = await JSZip.loadAsync(bytes);
  // Chart parts are numbered across every deck made in the process: "the chart" is the only one there.
  const chartPart = Object.keys(zip.files).find((n) => /^ppt\/charts\/chart\d+\.xml$/.test(n));
  return async (p: string) => (await zip.file(p === "ppt/charts/chart1.xml" && chartPart ? chartPart : p)?.async("string")) ?? "";
}

const combo = (extra: Record<string, unknown> = {}): DeckSpecInput => ({
  title: "Growth",
  slides: [
    {
      kind: "chart",
      title: "Users grew while churn fell",
      chart: {
        type: "column",
        categories: ["Q1", "Q2", "Q3", "Q4"],
        series: [
          { name: "Paying users", values: [2100, 3900, 6300, 10500] },
          { name: "Monthly churn", values: [0.061, 0.052, 0.046, 0.039], type: "line", secondaryAxis: true },
        ],
        ...extra,
      },
    },
  ],
});

describe("chart axis formats", () => {
  it("gives a rate on the second axis its own format", async () => {
    const { bytes } = await compile(combo({ numFmt: "#,##0", secondaryNumFmt: "0.0%" }));
    const chart = await (await read(bytes))("ppt/charts/chart1.xml");
    const formats = [...chart.matchAll(/<c:valAx>[\s\S]*?<c:numFmt formatCode="([^"]*)"/g)].map((m) => m[1]);
    expect(formats).toEqual(["#,##0", "0.0%"]);
  });

  it("defaults a share-like second series to 0% when the main format is not a percent", () => {
    const parsed = parseDeckSpec(combo());
    if (!parsed.ok) throw new Error("spec");
    const slide = parsed.spec.slides[0]!;
    if (slide.kind !== "chart") throw new Error("kind");
    expect(axisFormats(slide.chart)).toEqual({ primary: "#,##0", secondary: "0%" });
    expect(looksLikeShares([0.04, 0.05])).toBe(true);
    expect(looksLikeShares([2, 3])).toBe(false);
  });

  it("warns when a percent format sits on an axis of amounts", () => {
    const parsed = parseDeckSpec(combo({ numFmt: "0%" }));
    if (!parsed.ok) throw new Error("spec");
    const issues = checkDeckSpec(parsed.spec);
    expect(issues.some((i) => i.path === "slides[0].chart.numFmt" && /secondaryNumFmt 0%/.test(i.message))).toBe(true);
  });

  it("colours a series as given", async () => {
    const input = combo();
    (input.slides[0] as { chart: { series: { color?: string }[] } }).chart.series[0]!.color = "0E7C66";
    const { bytes } = await compile(input);
    expect(await (await read(bytes))("ppt/charts/chart1.xml")).toContain('val="0E7C66"');
  });
});

describe("deck theme part", () => {
  it("writes the spec's colours and fonts into the theme", async () => {
    const { bytes } = await compile({
      title: "Brand",
      theme: { headFont: "Georgia", bodyFont: "Verdana", colors: { accent: "7A2E8C", accent2: "E07A1F" } },
      slides: [{ kind: "title", title: "Brand deck" }],
    });
    const theme = await (await read(bytes))("ppt/theme/theme1.xml");
    expect(theme).toMatch(/<a:accent1><a:srgbClr val="7A2E8C"\/><\/a:accent1>/);
    expect(theme).toMatch(/<a:accent2><a:srgbClr val="E07A1F"\/><\/a:accent2>/);
    expect(theme).toMatch(/<a:majorFont>\s*<a:latin typeface="Georgia"/);
    expect(theme).toMatch(/<a:minorFont>\s*<a:latin typeface="Verdana"/);
    expect(theme).not.toContain("4472C4");
    expect((await validatePackage(bytes, "pptx")).issues).toEqual([]);
  });

  it("leaves a theme part without the slots alone", () => {
    expect(deckTheme("<x/>", { headFont: "A", colors: { ink: "000000", paper: "FFFFFF", accent: "111111", accent2: "222222", muted: "333333" } }, "B")).toBe("<x/>");
  });
});

describe("title and closing slides", () => {
  it("carry a real title placeholder", async () => {
    const { bytes } = await compile({ title: "T", slides: [{ kind: "title", title: "Opening" }, { kind: "closing", title: "Approve the plan" }] });
    const r = await read(bytes);
    for (const slide of ["ppt/slides/slide1.xml", "ppt/slides/slide2.xml"]) {
      const xml = await r(slide);
      expect(xml).toMatch(/<p:ph\b[^>]*type="title"/);
    }
    expect(await r("ppt/slides/slide2.xml")).toContain("Approve the plan");
  });
});

describe("deck tables", () => {
  it("never makes a column narrower than its longest word, bold header included", () => {
    const columns = ["Risk", "Impact", "Likelihood", "Owner", "Status"];
    const rows = [
      ["IT system migration slips into peak season and blocks dispatch and invoicing for weeks", "Medium", "Medium", "CTO", "Monitoring"],
      ["Customer concentration", "High", "Low", "CEO", "Open"],
    ];
    const { colW } = tableColumns(columns, rows, 12.3, 16);
    expect(colW[1]!).toBeGreaterThan(textWidth("Medium", 16, true) * 1.08);
    expect(colW[2]!).toBeGreaterThan(textWidth("Likelihood", 16, true) * 1.08);
  });
});

describe("cards", () => {
  it("draws no number badges when numbered is false", async () => {
    const cards = [
      { title: "Ana Ruiz", body: "CEO" },
      { title: "Ben Okafor", body: "CTO" },
      { title: "Chen Li", body: "Growth" },
    ];
    const numbered = await compile({ title: "T", slides: [{ kind: "cards", title: "The team", cards }] });
    const plain = await compile({ title: "T", slides: [{ kind: "cards", title: "The team", numbered: false, cards }] });
    const badges = async (bytes: Uint8Array) => ((await (await read(bytes))("ppt/slides/slide1.xml")).match(/prst="ellipse"/g) ?? []).length;
    expect(await badges(numbered.bytes)).toBe(3);
    expect(await badges(plain.bytes)).toBe(0);
  });
});

describe("waterfall labels", () => {
  it("labels the bars, not the invisible base, and signs the falls", async () => {
    const { bytes } = await compile({
      title: "T",
      slides: [
        {
          kind: "chart",
          title: "Profit rose",
          chart: { type: "waterfall", categories: ["2025", "Price", "Costs", "2026"], series: [{ name: "Profit", values: [4, 1.5, -0.3, 5.2] }], totalLast: true, showValues: true, numFmt: "0.0" },
        },
      ],
    });
    const chart = await (await read(bytes))("ppt/charts/chart1.xml");
    const sers = chart.match(/<c:ser>[\s\S]*?<\/c:ser>/g)!;
    expect(sers[0]).toContain('<c:dLbls><c:delete val="1"/></c:dLbls>');
    expect(sers[3]).toContain('formatCode="\\-0.0;\\-0.0;;"');
  });
});

describe("section threshold", () => {
  it("asks for section slides only above ten slides", () => {
    const deck = (n: number) => {
      const parsed = parseDeckSpec({
        title: "T",
        slides: [
          { kind: "title", title: "Opening" },
          ...Array.from({ length: n - 2 }, (_, i) => ({ kind: "stat" as const, title: `Figure ${i + 1} rose`, stats: [{ value: `${i + 1}`, caption: "units" }, { value: "2", caption: "teams" }] })),
          { kind: "closing", title: "Approve the plan", subtitle: "Decide this week" },
        ],
      });
      if (!parsed.ok) throw new Error(JSON.stringify(parsed.issues));
      return reviewDeckSpec(parsed.spec).some((f) => f.rule === "D6" && /no section slide/.test(f.message));
    };
    expect(deck(10)).toBe(false);
    expect(deck(11)).toBe(true);
  });
});

describe("template decks", () => {
  it("leaves the template's own colours out of the contrast check", async () => {
    const built = await buildDeck({ title: "T", slides: [{ kind: "title", title: "Opening" }] }, { template: await darkPptx(), render: "never" });
    if (!built.ok) throw new Error("build");
    expect(reviewDeckSpec(built.spec, { template: true }).some((f) => f.rule === "D4")).toBe(false);
  });

  it("shows the spec's footer and slide numbers, and light cover text on a dark cover", async () => {
    const spec: DeckSpecInput = {
      title: "T",
      footer: "Fernly · Seed round",
      slides: [
        { kind: "title", title: "Opening", subtitle: "Seed round" },
        { kind: "bullets", title: "Three reasons", bullets: ["One reason here", "Another reason", "A third one", "And a fourth reason"] },
      ],
    };
    const branded = await buildDeck(spec, { render: "never", theme: undefined } as never);
    if (!branded.ok) throw new Error("build");
    // A deck of ours, with its own footer text, is the template for a deck with another footer.
    const template = (await buildDeck({ ...spec, footer: "Old footer line" }, { render: "never" })) as { ok: true; bytes: Uint8Array };
    const built = await buildDeck(spec, { template: template.bytes, render: "never" });
    if (!built.ok) throw new Error("build");
    const zip = await JSZip.loadAsync(built.bytes);
    const all = (await Promise.all(Object.keys(zip.files).filter((n) => /^ppt\/(slides|slideLayouts|slideMasters)\/[^/]+\.xml$/.test(n)).map((n) => zip.file(n)!.async("string")))).join("\n");
    expect(all).not.toContain("Old footer line");
    const slide2 = (await zip.file("ppt/slides/slide2.xml")!.async("string"))!;
    expect(slide2).toContain("Fernly · Seed round");
    expect(slide2).toMatch(/type="slidenum"/);
    const slide1 = (await zip.file("ppt/slides/slide1.xml")!.async("string"))!;
    const subtitleRun = /<a:rPr\b[^>]*>(?:(?!<\/a:rPr>)[\s\S])*<\/a:rPr><a:t>Seed round<\/a:t>/.exec(slide1)?.[0] ?? "";
    expect(subtitleRun).toMatch(/<a:srgbClr val="FFFFFF"\/>|<a:srgbClr val="F[0-9A-F]{5}"\/>/);
  });
});

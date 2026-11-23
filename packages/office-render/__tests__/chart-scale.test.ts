import { describe, expect, it } from "vitest";
import JSZip from "jszip";
import { detachedPieLegends, flatLineChart, pieLegendGap } from "../src";

const chart = (plot: "lineChart" | "barChart", values: number[], min?: number) =>
  `<c:chartSpace><c:plotArea><c:${plot}><c:ser><c:cat><c:strRef><c:strCache><c:pt idx="0"><c:v>9999</c:v></c:pt></c:strCache></c:strRef></c:cat>` +
  `<c:val><c:numRef><c:numCache>${values.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join("")}</c:numCache></c:numRef></c:val></c:ser></c:${plot}>` +
  `<c:valAx><c:scaling><c:orientation val="minMax"/>${min === undefined ? "" : `<c:min val="${min}"/>`}</c:scaling></c:valAx></c:plotArea></c:chartSpace>`;

describe("flatLineChart", () => {
  it("flags a line whose data fills a sliver of a 0-based axis", () => {
    expect(flatLineChart("c.xml", chart("lineChart", [142, 158, 184]))).toEqual({ part: "c.xml", dataMin: 142, dataMax: 184, axisMin: 0, fill: 0.23 });
  });

  it("passes the same line on an axis that starts near the data", () => {
    expect(flatLineChart("c.xml", chart("lineChart", [142, 158, 184], 120))).toBeNull();
  });

  it("ignores category labels, bars, lines that span the axis, and data Office scales itself", () => {
    expect(flatLineChart("c.xml", chart("lineChart", [18, 10, 5]))).toBeNull();
    expect(flatLineChart("c.xml", chart("barChart", [142, 158, 184]))).toBeNull();
    // Smallest value above 5/6 of the largest: Office's auto axis already starts near the data.
    expect(flatLineChart("c.xml", chart("lineChart", [170, 184]))).toBeNull();
    expect(flatLineChart("c.xml", chart("lineChart", [-5, 142, 184]))).toBeNull();
  });
});

const pie = (labels: string[], opts: { pos?: string; sz?: number; manual?: boolean; plot?: string } = {}) =>
  `<c:chartSpace><c:chart><c:plotArea><c:layout/><c:${opts.plot ?? "pieChart"}><c:ser><c:cat><c:strRef><c:strCache>` +
  labels.map((l, i) => `<c:pt idx="${i}"><c:v>${l}</c:v></c:pt>`).join("") +
  `</c:strCache></c:strRef></c:cat><c:val><c:numRef><c:numCache><c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser></c:${opts.plot ?? "pieChart"}></c:plotArea>` +
  `<c:legend><c:legendPos val="${opts.pos ?? "r"}"/>${opts.manual ? "<c:layout><c:manualLayout/></c:layout>" : ""}<c:overlay val="0"/>` +
  `<c:txPr><a:p><a:pPr><a:defRPr sz="${(opts.sz ?? 14) * 100}"/></a:pPr></a:p></c:txPr></c:legend></c:chart></c:chartSpace>`;

const LABELS = ["E-shopy", "Priemysel", "Maloobchod", "Ostatné"];

describe("pieLegendGap", () => {
  it("measures the legend 3 in from the pie on a full-width chart slide", () => {
    // 12.13 x 5.2 in frame (budget-deck-sk slide 6 before the fix): LibreOffice drew a 2.95 in gap.
    expect(pieLegendGap(pie(LABELS), 12.13, 5.2)).toBeCloseTo(3.0, 1);
  });

  it("keeps a frame sized to the pie and its legend under the limit", () => {
    expect(pieLegendGap(pie(LABELS), 7.4, 5.2)!).toBeLessThan(1);
  });

  it("grows the legend with its longest label and font size", () => {
    const short = pieLegendGap(pie(LABELS), 12.13, 5.2)!;
    expect(pieLegendGap(pie([...LABELS, "Veľkoobchod a distribúcia"]), 12.13, 5.2)!).toBeLessThan(short);
    expect(pieLegendGap(pie(LABELS, { sz: 24 }), 12.13, 5.2)!).toBeLessThan(short);
  });

  it("judges doughnuts too, and skips bottom legends, hand-placed legends and other plots", () => {
    expect(pieLegendGap(pie(LABELS, { plot: "doughnutChart" }), 12.13, 5.2)).toBeCloseTo(3.0, 1);
    expect(pieLegendGap(pie(LABELS, { pos: "b" }), 12.13, 5.2)).toBeNull();
    expect(pieLegendGap(pie(LABELS, { manual: true }), 12.13, 5.2)).toBeNull();
    expect(pieLegendGap(pie(LABELS, { plot: "barChart" }), 12.13, 5.2)).toBeNull();
  });
});

describe("detachedPieLegends", () => {
  const deck = async (cxIn: number) => {
    const zip = new JSZip();
    const emu = (n: number) => Math.round(n * 914_400);
    zip.file(
      "ppt/slides/slide2.xml",
      `<p:sld><p:graphicFrame><p:xfrm><a:off x="0" y="0"/><a:ext cx="${emu(cxIn)}" cy="${emu(5.2)}"/></p:xfrm>` +
        `<a:graphic><a:graphicData><c:chart r:id="rId1"/></a:graphicData></a:graphic></p:graphicFrame></p:sld>`,
    );
    zip.file(
      "ppt/slides/_rels/slide2.xml.rels",
      `<Relationships><Relationship Id="rId1" Type="chart" Target="/ppt/charts/chart1.xml"/></Relationships>`,
    );
    zip.file("ppt/charts/chart1.xml", pie(LABELS));
    return zip.generateAsync({ type: "uint8array" });
  };

  it("follows the slide's chart relationship and reports a detached legend", async () => {
    expect(await detachedPieLegends(await deck(12.13))).toEqual([{ slide: "ppt/slides/slide2.xml", chart: "ppt/charts/chart1.xml", gapIn: 3.01 }]);
  });

  it("reports nothing for a frame sized to the pie", async () => {
    expect(await detachedPieLegends(await deck(7.4))).toEqual([]);
  });
});

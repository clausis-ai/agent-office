import type { Brief } from "./briefs.ts";

// Briefs with a planted defect each. `run.ts --seeded` scores them, and every
// one must fail its gate: the CI job runs it and fails when the scorecard
// stays green, so a scan that stops seeing a defect is noticed.

export const SEEDED: Brief[] = [
  {
    id: "seeded-formula-error",
    format: "workbook",
    brief: "A division by an empty cell: a formula error.",
    expectCharts: 0,
    spec: {
      sheets: [
        {
          name: "Margin",
          cells: [
            { ref: "A1", value: "Revenue", role: "label" },
            { ref: "B1", value: 1000, role: "input" },
            { ref: "A2", value: "Units", role: "label" },
            { ref: "A3", value: "Revenue per unit", role: "label" },
            { ref: "B3", formula: "=B1/B2", role: "calc" },
          ],
        },
      ],
    },
  },
  {
    id: "seeded-clipped-label",
    format: "workbook",
    brief: "A long label in a merge of two narrow columns next to a filled cell: clipped text.",
    expectCharts: 0,
    spec: {
      sheets: [
        {
          name: "Inputs",
          // A lone label in a narrow column is now widened or wrapped by the compiler; a merge is not.
          merges: ["A1:B1"],
          columns: [
            { col: "A", width: 8 },
            { col: "B", width: 8 },
          ],
          cells: [
            { ref: "A1", value: "Average monthly subscription revenue per customer", role: "label" },
            { ref: "C1", value: 49, role: "input" },
          ],
        },
      ],
    },
  },
  {
    id: "seeded-broken-word",
    format: "deck",
    brief: "A word too long for its column: broken across lines.",
    expectCharts: 0,
    spec: {
      title: "Seeded defect",
      slides: [
        {
          kind: "twoColumn",
          title: "Two columns",
          left: { heading: "Left", bullets: ["Internationalisationsbeauftragtenstellvertretung"] },
          right: { heading: "Right", bullets: ["Short"] },
        },
      ],
    },
  },
  {
    id: "seeded-missing-chart",
    format: "deck",
    brief: "The brief asks for a chart and the deck has none.",
    expectCharts: 1,
    spec: { title: "Seeded defect", slides: [{ kind: "bullets", title: "Revenue by quarter", bullets: ["Q1 1.1", "Q2 1.3"] }] },
  },
  {
    id: "seeded-typed-numbers",
    format: "document",
    brief: "A numbered list typed as paragraphs: no Word numbering.",
    expectCharts: 0,
    spec: {
      title: "Seeded defect",
      blocks: [
        { kind: "heading", level: 1, text: "Rules" },
        { kind: "paragraph", text: "1. Submit claims within 30 days." },
        { kind: "paragraph", text: "2. Attach a receipt." },
      ],
    },
  },
];

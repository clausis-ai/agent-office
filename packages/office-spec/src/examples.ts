import type { DeckSpecInput } from "./deck";
import type { DocumentSpecInput } from "./document";
import type { WorkbookSpecInput } from "./workbook";

// Reference specs: golden inputs for the compilers and the shape the tools show
// the model. Every slide kind and every workbook feature appears once.

const months = ["Jan 2026", "Feb 2026", "Mar 2026", "Apr 2026", "May 2026", "Jun 2026"];

export const EXAMPLE_WORKBOOK_SPEC: WorkbookSpecInput = {
  locale: "en-US",
  title: "Cash plan H1 2026",
  font: { name: "Arial", size: 10 },
  styles: [
    { id: "usd", numFmt: '"$"#,##0' },
    { id: "pct", numFmt: "0.0%" },
    { id: "h1", bold: true, fontSize: 14 },
  ],
  names: [
    { name: "UnitPrice", ref: "'Assumptions'!$B$3", comment: "Average net unit price" },
    { name: "CostRatio", ref: "'Assumptions'!$B$4" },
    { name: "FixedCost", ref: "'Assumptions'!$B$5" },
  ],
  sheets: [
    {
      name: "Assumptions",
      tabColor: "1F4E79",
      columns: [
        { col: "A", width: 34 },
        { col: "B", width: 16 },
      ],
      cells: [
        { ref: "A1", value: "Assumptions (blue = input)", style: "h1" },
        { ref: "A3", value: "Unit price", role: "label" },
        { ref: "B3", value: 125, role: "input", style: "usd", note: "2025 average price, from the price list" },
        { ref: "A4", value: "Variable cost ratio", role: "label" },
        { ref: "B4", value: 0.42, role: "input", style: "pct" },
        { ref: "A5", value: "Fixed cost per month", role: "label" },
        { ref: "B5", value: 18_000, role: "input", style: "usd" },
      ],
      validations: [{ range: "B4", type: "decimal", min: 0, max: 1, error: "A value between 0 and 100%" }],
    },
    {
      name: "Plan",
      freeze: { rows: 1, cols: 1 },
      tables: [
        {
          name: "MonthlyPlan",
          at: "A1",
          banded: true,
          totalsRow: true,
          columns: [
            { header: "Month", width: 14 },
            { header: "Units", numFmt: "#,##0", role: "input", total: "sum" },
            { header: "Revenue", numFmt: '"$"#,##0', role: "calc", width: 16, total: "sum" },
            { header: "Cost", numFmt: '"$"#,##0', role: "calc", width: 16, total: "sum" },
            { header: "Profit", numFmt: '"$"#,##0', role: "calc", width: 16, total: "sum" },
          ],
          rows: months.map((m, i) => {
            const r = i + 2;
            return [
              m,
              300 + i * 25,
              { formula: `B${r}*UnitPrice` },
              { formula: `C${r}*CostRatio+FixedCost` },
              { formula: `C${r}-D${r}` },
            ];
          }),
        },
      ],
      cells: [
        { ref: "G1", value: "Average monthly profit", role: "label" },
        { ref: "G2", formula: "=AVERAGE(E2:E7)", role: "calc", style: "usd" },
      ],
      conditionalFormats: [
        { range: "E2:E7", rule: { type: "cellIs", operator: "lt", value: 0 }, style: { fontColor: "C00000" } },
      ],
      charts: [
        {
          type: "column",
          title: "Revenue and profit by month",
          anchor: "G4",
          widthCols: 8,
          heightRows: 16,
          categories: "Plan!$A$2:$A$7",
          series: [
            { name: "Revenue", values: "Plan!$C$2:$C$7", color: "1F4E79" },
            { name: "Profit", values: "Plan!$E$2:$E$7", color: "D97706" },
          ],
          yAxis: { numFmt: '"$"#,##0' },
          legend: "bottom",
        },
      ],
    },
  ],
};

export const EXAMPLE_DECK_SPEC: DeckSpecInput = {
  lang: "en-US",
  title: "Quarterly business review",
  company: "Northwind Supply Ltd.",
  theme: { headFont: "Arial", bodyFont: "Arial", colors: { accent: "0F766E", accent2: "D97706" } },
  footer: "Northwind Supply Ltd. · Confidential",
  slides: [
    { kind: "title", title: "Quarterly business review", subtitle: "Q3 2026", notes: "Welcome, agenda." },
    { kind: "section", title: "Results", subtitle: "Revenue, regions, key figures" },
    {
      kind: "bullets",
      title: "Three key messages",
      bullets: [
        "Revenue grew 18% on the previous quarter",
        { text: "The northern region passed $4 million for the first time", level: 0 },
        { text: "New key account: Harbor Logistics", level: 1 },
        "Churn stayed below 4%",
      ],
    },
    {
      kind: "twoColumn",
      title: "Challenges and actions",
      left: { heading: "Challenges", bullets: ["Longer payment terms", "Staff shortage in logistics"] },
      right: { heading: "Actions", bullets: ["Deposit on orders above $50,000", "Two new warehouse staff in November"] },
    },
    {
      kind: "table",
      title: "Revenue by region ($100k)",
      columns: ["Region", "Q2", "Q3", "Change"],
      rows: [
        ["Capital", 58.2, 64.9, "+11.5%"],
        ["North", 33.1, 41.7, "+26.0%"],
        ["East", 22.4, 27.3, "+21.9%"],
        ["Total", 113.7, 133.9, "+17.8%"],
      ],
      align: ["left", "right", "right", "right"],
      highlightLastRow: true,
    },
    {
      kind: "chart",
      title: "Revenue by quarter",
      chart: {
        type: "column",
        categories: ["Q4 2025", "Q1 2026", "Q2 2026", "Q3 2026"],
        series: [
          { name: "Capital", values: [55.1, 56.8, 58.2, 64.9] },
          { name: "Regions", values: [61.0, 66.3, 74.4, 90.6] },
        ],
        unit: "$100k",
        numFmt: "#,##0.0",
      },
      takeaway: "The regions bring in 58% of revenue.",
    },
    {
      kind: "stat",
      title: "Key figures",
      stats: [
        { value: "+18%", caption: "revenue growth quarter on quarter" },
        { value: "31%", caption: "share of new customers" },
        { value: "<4%", caption: "churn" },
      ],
    },
    {
      kind: "imageText",
      title: "The new northern warehouse",
      image: { src: "asset:north-warehouse", alt: "Outside view of the northern warehouse" },
      imageSide: "left",
      body: "26,000 sq ft, open since September; delivery time is one day shorter.",
    },
    {
      kind: "timeline",
      title: "Roadmap to 2027",
      steps: [
        { label: "Q4 2026", title: "Deposits", body: "On orders above $50,000" },
        { label: "Q1 2027", title: "Energy", body: "Fixed-price contract" },
        { label: "Q2 2027", title: "South", body: "New sales office" },
      ],
    },
    { kind: "closing", title: "Thank you!", contact: "finance@northwind.example" },
  ],
};

export const EXAMPLE_DOCUMENT_SPEC: DocumentSpecInput = {
  lang: "en-US",
  title: "Supplier review 2026",
  subtitle: "Findings and next steps for the purchasing team",
  font: "Arial",
  page: { size: "A4", orientation: "portrait" },
  header: "Supplier review 2026",
  footer: "Internal",
  blocks: [
    { kind: "heading", level: 1, text: "Summary" },
    {
      kind: "paragraph",
      text: [
        "Three suppliers cover ",
        { text: "82% of spend", bold: true },
        ". Two contracts renew in March, so the team has ",
        { text: "eight weeks", italic: true },
        " to renegotiate.",
      ],
    },
    { kind: "heading", level: 2, text: "What we found" },
    {
      kind: "list",
      style: "bullet",
      items: [
        "Delivery times grew by four days on average",
        { text: "Two suppliers missed the agreed quality level", level: 0 },
        { text: "Packaging defects in the second quarter", level: 1 },
        "Prices held flat in every category",
      ],
    },
    { kind: "heading", level: 3, text: "Spend by supplier" },
    {
      kind: "table",
      columns: ["Supplier", "Spend (USD)", "Share"],
      rows: [
        ["North Freight", 412000, "41%"],
        ["Delta Parts", 254000, "25%"],
        ["Keystone Pack", 160000, "16%"],
        ["Others", 180000, "18%"],
      ],
      total: true,
    },
    { kind: "pageBreak" },
    { kind: "heading", level: 1, text: "Next steps" },
    {
      kind: "list",
      style: "number",
      items: [
        "Ask the two renewing suppliers for revised terms",
        { text: "Include delivery time penalties", level: 1 },
        { text: "Include a quality clause", level: 1 },
        "Shortlist one alternative supplier per category",
        "Report back to the owner in February",
      ],
    },
  ],
};

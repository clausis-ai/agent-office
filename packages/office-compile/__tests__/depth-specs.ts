import type { DeckSpecInput, WorkbookSpecInput } from "@vatsonai/office-spec";

// Specs that use the Excel and deck depth features together: conditional
// formats, validation, named ranges, combo and waterfall charts, sparklines,
// print setup, format presets; image, quote, agenda, comparison and KPI slides.

const months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun"];
const revenue = [42_000, 45_500, 39_800, 51_200, 55_900, 58_300];
const margin = [0.31, 0.33, 0.29, 0.34, 0.36, 0.35];

export const DEPTH_WORKBOOK: WorkbookSpecInput = {
  locale: "en-US",
  title: "Sales by month",
  names: [{ name: "Target", ref: "'Inputs'!$B$2" }, { name: "Regions", ref: "'Inputs'!$D$2:$D$4" }],
  sheets: [
    {
      name: "Inputs",
      cells: [
        { ref: "A1", value: "Input", role: "header" },
        { ref: "B1", value: "Value", role: "header" },
        { ref: "A2", value: "Monthly target", role: "label" },
        { ref: "B2", value: 48_000, role: "input", style: { numFmt: "currency" } },
        { ref: "D1", value: "Regions", role: "header" },
        { ref: "D2", value: "North" },
        { ref: "D3", value: "South" },
        { ref: "D4", value: "West" },
      ],
    },
    {
      name: "Sales",
      freeze: { rows: 1, cols: 1 },
      print: { repeatRows: 1, landscape: true, fitWidth: true },
      tables: [
        {
          name: "Monthly",
          at: "A1",
          columns: [
            { header: "Month" },
            { header: "Region" },
            { header: "Revenue", numFmt: "currency", role: "input" },
            { header: "Margin", numFmt: "percent:1", role: "input" },
            { header: "vs target", numFmt: "currency" },
            { header: "Revenue (k)", numFmt: "thousands" },
          ],
          rows: months.map((m, i) => [m, ["North", "South", "West"][i % 3]!, revenue[i]!, margin[i]!, { formula: `C${i + 2}-Target` }, { formula: `C${i + 2}` }]),
        },
      ],
      cells: [
        { ref: "H1", value: "Trend", role: "header" },
        { ref: "H2", value: "Revenue" },
      ],
      sparklines: [{ at: "I2", range: "C2:C7", type: "line", markers: true, highLow: true }],
      conditionalFormats: [
        { range: "C2:C7", rule: { type: "dataBar", color: "5B9BD5" } },
        { range: "D2:D7", rule: { type: "iconSet", icons: "3arrows" } },
        { range: "E2:E7", rule: { type: "cellIs", operator: "lt", value: 0 } },
        { range: "C2:C7", rule: { type: "top", rank: 2 } },
        { range: "B2:B7", rule: { type: "containsText", text: "North" }, style: { bold: true } },
      ],
      validations: [
        { range: "B2:B7", type: "list", source: "Regions", promptTitle: "Region", prompt: "Pick a region from the list", error: "Use a region from the Inputs sheet" },
        { range: "D2:D7", type: "decimal", min: 0, max: 1, prompt: "Margin between 0% and 100%", errorStyle: "warning" },
      ],
      charts: [
        {
          type: "column",
          title: "Revenue and margin",
          anchor: "A10",
          widthCols: 9,
          heightRows: 16,
          categories: "Sales!A2:A7",
          series: [
            { name: "Revenue", values: "Sales!C2:C7" },
            { name: "Margin", values: "Sales!D2:D7", type: "line", secondaryAxis: true },
          ],
          yAxis: { numFmt: "thousands" },
          y2Axis: { title: "Margin", numFmt: "percent" },
        },
        {
          type: "column",
          stacked: "percent",
          title: "Share of revenue and cost",
          anchor: "K10",
          widthCols: 8,
          categories: "Sales!A2:A7",
          series: [
            { name: "Revenue", values: "Sales!C2:C7" },
            { name: "vs target", values: "Sales!F2:F7" },
          ],
        },
      ],
    },
    {
      name: "Bridge",
      cells: [
        { ref: "A1", value: "Step", role: "header" },
        { ref: "B1", value: "Amount", role: "header" },
        ...[
          ["Opening cash", 120_000],
          ["Sales", 64_000],
          ["Payroll", -48_000],
          ["Rent", -12_000],
          ["Closing cash", 124_000],
        ].flatMap(([label, value], i) => [
          { ref: `A${i + 2}`, value: label as string, role: "label" as const },
          { ref: `B${i + 2}`, value: value as number, role: "input" as const, style: { numFmt: "currency:EUR" } },
        ]),
      ],
      charts: [{ type: "waterfall", title: "Cash bridge", anchor: "D2", categories: "Bridge!A2:A6", series: [{ name: "Cash", values: "Bridge!B2:B6" }], totalLast: true }],
    },
  ],
};

// A 1x1 teal PNG and a small SVG: enough for image placement and fallback tests.
export const PNG_1PX = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkqPv/HwAFOAKMyBnFwQAAAABJRU5ErkJggg==";
export const SVG_CHART =
  "data:image/svg+xml;base64," +
  Buffer.from(
    '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 400 300" width="400" height="300"><rect width="400" height="300" fill="#E0F2F1"/><rect x="40" y="160" width="60" height="100" fill="#0F766E"/><rect x="140" y="110" width="60" height="150" fill="#0F766E"/><rect x="240" y="60" width="60" height="200" fill="#D97706"/><text x="40" y="40" font-size="28" fill="#1F2937">Growth</text></svg>',
  ).toString("base64");

export const DEPTH_DECK: DeckSpecInput = {
  lang: "en-US",
  title: "Quarterly review",
  footer: "Northwind | Internal",
  slides: [
    { kind: "title", title: "Quarterly review", subtitle: "Sales and operations", notes: "Welcome everyone." },
    { kind: "agenda", title: "Agenda", items: ["Results", { title: "Customers", detail: "Wins and losses" }, "Plan"], notes: "Three parts." },
    {
      kind: "kpis",
      title: "Key figures",
      items: [
        { value: "$4.2M", label: "Revenue", delta: "+12%", trend: "up", icon: "chart" },
        { value: "38%", label: "Gross margin", delta: "+2 pt", trend: "up", icon: "percent" },
        { value: "412", label: "Customers", delta: "-3", trend: "down", icon: "users" },
        { value: "27 days", label: "Days to pay", trend: "flat", icon: "clock" },
      ],
      notes: "Revenue grew, customers dipped.",
    },
    {
      kind: "chart",
      title: "Revenue and margin",
      chart: {
        type: "column",
        categories: months,
        series: [
          { name: "Revenue", values: revenue },
          { name: "Margin %", values: margin.map((m) => Math.round(m * 100)), type: "line", secondaryAxis: true },
        ],
        numFmt: "#,##0",
      },
    },
    {
      kind: "chart",
      title: "Cash bridge",
      chart: { type: "waterfall", categories: ["Opening", "Sales", "Payroll", "Rent", "Closing"], series: [{ name: "Cash", values: [120, 64, -48, -12, 124] }], totalLast: true, unit: "EUR thousands" },
    },
    { kind: "imageText", title: "New warehouse", image: { src: SVG_CHART, alt: "Bar drawing of growth", fit: "cover" }, bullets: ["Opened in March", "Twice the floor space"] },
    { kind: "quote", quote: "The new portal cut our ordering time in half.", attribution: "Head of purchasing", role: "Customer" },
    {
      kind: "comparison",
      title: "Options for the new system",
      options: ["Build", "Buy"],
      rows: [
        { criterion: "Cost in year one", values: ["High", "Medium"] },
        { criterion: "Fits our process", values: [true, false] },
        { criterion: "Live in three months", values: [false, true] },
      ],
      highlight: 1,
    },
    { kind: "closing", title: "Thank you", contact: "sales@example.com" },
  ],
};

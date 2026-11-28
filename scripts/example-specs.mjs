// Hand-written specs for the deterministic examples in examples/files/.
// `pnpm examples` writes each tool input to examples/files/<slug>/spec.json,
// runs it through the eve-office tool and renders the previews. The CI test
// (packages/eve-office/test/examples.test.ts) runs the spec.json files again.

const months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun"];
const cols = ["B", "C", "D", "E", "F", "G"];
const usd = '"$"#,##0';

/** Six-month cash plan: inputs, live formulas, a totals column and a chart. */
const cashFlowPlan = {
  locale: "en-US",
  title: "Cash flow plan H1 2027",
  font: { name: "Arial", size: 10 },
  styles: [
    { id: "title", bold: true, fontSize: 14 },
    { id: "head", bold: true, fill: "E5EDF5", align: "right", border: "bottom" },
    { id: "headLeft", bold: true, fill: "E5EDF5", border: "bottom" },
    { id: "usd", numFmt: usd },
    { id: "pct", numFmt: "0%" },
    { id: "total", bold: true, numFmt: usd, border: "top" },
  ],
  sheets: [
    {
      name: "Cash flow",
      freeze: { rows: 8, cols: 1 },
      columns: [{ col: "A", width: 30 }, ...cols.map((col) => ({ col, width: 11 })), { col: "H", width: 12 }],
      cells: [
        { ref: "A1", value: "Cash flow plan, January to June 2027", style: "title" },
        { ref: "A3", value: "Opening cash", role: "label" },
        { ref: "B3", value: 40_000, role: "input", style: "usd", note: "Bank balance on 31 December 2026" },
        { ref: "A4", value: "Monthly growth in sales", role: "label" },
        { ref: "B4", value: 0.04, role: "input", style: "pct" },
        { ref: "A5", value: "Materials, share of sales", role: "label" },
        { ref: "B5", value: 0.38, role: "input", style: "pct" },
        { ref: "A6", value: "Rent and salaries per month", role: "label" },
        { ref: "B6", value: 21_000, role: "input", style: "usd" },
        { ref: "A8", value: "Month", style: "headLeft" },
        ...cols.map((col, i) => ({ ref: `${col}8`, value: `${months[i]} 2027`, style: "head" })),
        { ref: "H8", value: "Total", style: "head" },
        { ref: "A9", value: "Sales", role: "label" },
        { ref: "B9", value: 52_000, role: "input", style: "usd" },
        ...cols.slice(1).map((col, i) => ({ ref: `${col}9`, formula: `=${cols[i]}9*(1+$B$4)`, role: "calc", style: "usd" })),
        { ref: "A10", value: "Materials", role: "label" },
        ...cols.map((col) => ({ ref: `${col}10`, formula: `=-${col}9*$B$5`, role: "calc", style: "usd" })),
        { ref: "A11", value: "Rent and salaries", role: "label" },
        ...cols.map((col) => ({ ref: `${col}11`, formula: "=-$B$6", role: "calc", style: "usd" })),
        { ref: "A12", value: "Net cash flow", role: "label", style: { bold: true } },
        ...cols.map((col) => ({ ref: `${col}12`, formula: `=SUM(${col}9:${col}11)`, role: "calc", style: "total" })),
        { ref: "A13", value: "Closing cash", role: "label", style: { bold: true } },
        { ref: "B13", formula: "=$B$3+B12", role: "calc", style: "total" },
        ...cols.slice(1).map((col, i) => ({ ref: `${col}13`, formula: `=${cols[i]}13+${col}12`, role: "calc", style: "total" })),
        ...[9, 10, 11, 12].map((r) => ({ ref: `H${r}`, formula: `=SUM(B${r}:G${r})`, role: "calc", style: r === 12 ? "total" : "usd" })),
      ],
      charts: [
        {
          type: "column",
          title: "Closing cash by month",
          anchor: "A15",
          widthCols: 8,
          heightRows: 16,
          categories: "'Cash flow'!$B$8:$G$8",
          series: [{ name: "Closing cash", values: "'Cash flow'!$B$13:$G$13", color: "1F4E79" }],
          yAxis: { numFmt: usd },
          legend: "none",
        },
      ],
    },
  ],
};

const budgetLines = [
  ["Salaries", 182_000, 185_400],
  ["Rent and utilities", 36_000, 35_200],
  ["Marketing", 24_000, 31_900],
  ["Software", 9_600, 10_100],
  ["Travel", 12_000, 7_300],
  ["Training", 6_000, 6_250],
  ["Office supplies", 3_000, 2_100],
];
const firstLine = 7;
const lastLine = firstLine + budgetLines.length - 1;
const totalRow = lastLine + 1;

/** Budget vs actual for one quarter: variance, variance % and a flag column. */
const budgetVsActual = {
  locale: "en-US",
  title: "Budget vs actual Q3 2026",
  font: { name: "Arial", size: 10 },
  styles: [
    { id: "title", bold: true, fontSize: 14 },
    { id: "head", bold: true, fill: "E5EDF5", align: "right", border: "bottom" },
    { id: "headLeft", bold: true, fill: "E5EDF5", border: "bottom" },
    { id: "usd", numFmt: usd },
    { id: "pct", numFmt: "0.0%" },
    { id: "total", bold: true, numFmt: usd, border: "top" },
    { id: "totalPct", bold: true, numFmt: "0.0%", border: "top" },
  ],
  sheets: [
    {
      name: "Q3 2026",
      freeze: { rows: 6, cols: 1 },
      columns: [
        { col: "A", width: 22 },
        { col: "B", width: 12 },
        { col: "C", width: 12 },
        { col: "D", width: 12 },
        { col: "E", width: 12 },
        { col: "F", width: 10 },
      ],
      cells: [
        { ref: "A1", value: "Operating costs: budget vs actual, Q3 2026", style: "title" },
        { ref: "A3", value: "Flag threshold (variance % above this is flagged)", role: "label" },
        { ref: "B3", value: 0.05, role: "input", style: "pct", note: "Agreed with the finance team" },
        { ref: "A6", value: "Cost line", style: "headLeft" },
        { ref: "B6", value: "Budget", style: "head" },
        { ref: "C6", value: "Actual", style: "head" },
        { ref: "D6", value: "Variance", style: "head" },
        { ref: "E6", value: "Variance %", style: "head" },
        { ref: "F6", value: "Flag", style: "head" },
        ...budgetLines.flatMap(([name, budget, actual], i) => {
          const r = firstLine + i;
          return [
            { ref: `A${r}`, value: name, role: "label" },
            { ref: `B${r}`, value: budget, role: "input", style: "usd" },
            { ref: `C${r}`, value: actual, role: "input", style: "usd" },
            { ref: `D${r}`, formula: `=C${r}-B${r}`, role: "calc", style: "usd" },
            { ref: `E${r}`, formula: `=IF(B${r}=0,0,D${r}/B${r})`, role: "calc", style: "pct" },
            { ref: `F${r}`, formula: `=IF(ABS(E${r})>$B$3,"Check","OK")`, role: "calc", style: { align: "right" } },
          ];
        }),
        { ref: `A${totalRow}`, value: "Total", role: "label", style: { bold: true } },
        { ref: `B${totalRow}`, formula: `=SUM(B${firstLine}:B${lastLine})`, role: "calc", style: "total" },
        { ref: `C${totalRow}`, formula: `=SUM(C${firstLine}:C${lastLine})`, role: "calc", style: "total" },
        { ref: `D${totalRow}`, formula: `=C${totalRow}-B${totalRow}`, role: "calc", style: "total" },
        { ref: `E${totalRow}`, formula: `=IF(B${totalRow}=0,0,D${totalRow}/B${totalRow})`, role: "calc", style: "totalPct" },
        { ref: `F${totalRow}`, formula: `=IF(ABS(E${totalRow})>$B$3,"Check","OK")`, role: "calc", style: { bold: true, align: "right", border: "top" } },
      ],
      conditionalFormats: [
        { range: `F${firstLine}:F${totalRow}`, rule: { type: "cellIs", operator: "eq", value: "Check" }, style: { bold: true, fontColor: "B91C1C", fill: "FDE2E2" } },
        { range: `D${firstLine}:D${lastLine}`, rule: { type: "cellIs", operator: "gt", value: 0 }, style: { fontColor: "B91C1C" } },
      ],
      charts: [
        {
          type: "bar",
          title: "Budget and actual by cost line",
          anchor: `A${totalRow + 3}`,
          widthCols: 6,
          heightRows: 18,
          categories: `'Q3 2026'!$A$${firstLine}:$A$${lastLine}`,
          series: [
            { name: "Budget", values: `'Q3 2026'!$B$${firstLine}:$B$${lastLine}`, color: "9CB3C9" },
            { name: "Actual", values: `'Q3 2026'!$C$${firstLine}:$C$${lastLine}`, color: "1F4E79" },
          ],
          yAxis: { numFmt: usd },
          legend: "bottom",
        },
      ],
    },
  ],
};

/** Quarterly update: title, stat slide, chart, two columns, next steps. */
const quarterlyUpdate = {
  lang: "en-US",
  title: "Q3 2026 update",
  company: "Harbor Bikes",
  theme: { headFont: "Arial", bodyFont: "Arial", colors: { accent: "1F4E79", accent2: "D97706" } },
  footer: "Harbor Bikes · Q3 2026 update",
  slides: [
    { kind: "title", title: "Q3 2026 update", subtitle: "Sales, service and the plan to spring" },
    {
      kind: "stat",
      title: "The quarter in three numbers",
      stats: [
        { value: "$242k", caption: "Revenue in Q3, up 9% on Q3 2025" },
        { value: "47%", caption: "Share of revenue from service and repairs" },
        { value: "4.8", caption: "Average customer rating out of 5" },
      ],
    },
    {
      kind: "chart",
      title: "Service revenue passed bike sales in September",
      takeaway: "Repairs and fittings grew every month of the quarter.",
      chart: {
        type: "column",
        categories: ["July", "August", "September"],
        series: [
          { name: "Bike sales", values: [48, 44, 39] },
          { name: "Service", values: [31, 38, 42] },
        ],
        unit: "USD thousands",
      },
    },
    {
      kind: "twoColumn",
      title: "What worked and what did not",
      left: { heading: "Worked", bullets: ["Same-day repair slots", "Fitting sessions booked online", "Loyalty card for service"] },
      right: { heading: "Did not work", bullets: ["Discounts on last year's models", "Saturday opening until 8 pm", "Paper flyers"] },
    },
    {
      kind: "bullets",
      title: "Next steps",
      bullets: [
        "Hire a second mechanic before November",
        "Move the service desk to the front of the store",
        "Agree the spring order with two suppliers by January",
      ],
    },
  ],
};

/** Board update: agenda, results table, timeline, risks, the decision asked for. */
const boardUpdate = {
  lang: "en-US",
  title: "Board update, November 2026",
  company: "Northwind Foods",
  theme: { headFont: "Arial", bodyFont: "Arial", colors: { accent: "0F766E", accent2: "B45309" } },
  footer: "Northwind Foods · Board update · Confidential",
  slides: [
    { kind: "title", title: "Board update", subtitle: "November 2026 · Results, second plant and one decision" },
    {
      kind: "table",
      title: "Results to the end of October",
      columns: ["Measure", "Plan", "Actual", "Difference"],
      rows: [
        ["Revenue (USD m)", 18.4, 19.1, "+0.7"],
        ["Gross margin", "34%", "33%", "-1 pt"],
        ["Operating costs (USD m)", 4.2, 4.0, "-0.2"],
        ["Cash at month end (USD m)", 3.1, 3.6, "+0.5"],
      ],
      align: ["left", "right", "right", "right"],
    },
    {
      kind: "timeline",
      title: "Second plant: the road to first production",
      steps: [
        { label: "Dec 2026", title: "Lease signed", body: "Ten-year lease, option to buy" },
        { label: "Feb 2027", title: "Fit-out", body: "Cold store and two lines" },
        { label: "Apr 2027", title: "Hiring", body: "24 operators, 2 shift leads" },
        { label: "Jun 2027", title: "Trial runs", body: "Customer samples signed off" },
        { label: "Aug 2027", title: "First production", body: "One shift, five days" },
      ],
    },
    {
      kind: "bullets",
      title: "Risks we are watching",
      bullets: [
        "Packaging prices rise again in the first quarter",
        { text: "Two suppliers asked for new contracts", level: 1 },
        "The fit-out contractor has a full order book",
        "Hiring operators in the area takes about ten weeks",
      ],
    },
    {
      kind: "closing",
      title: "Decision for the board",
      subtitle: "Approve the second plant lease and a fit-out budget of USD 2.4 million.",
    },
  ],
};

/** Expense policy: headings, a table of limits and a numbered procedure. */
const expensePolicy = {
  lang: "en-US",
  title: "Expense policy",
  subtitle: "How to spend, approve and claim company money",
  font: "Arial",
  page: { size: "Letter", orientation: "portrait" },
  header: "Expense policy",
  footer: "Internal · Version 1.1",
  blocks: [
    { kind: "heading", level: 1, text: "Purpose" },
    {
      kind: "paragraph",
      text: [
        "This policy explains which costs the company pays and how to claim them. It applies to ",
        { text: "every employee and contractor", bold: true },
        " who spends money for the company.",
      ],
    },
    { kind: "heading", level: 1, text: "Rules" },
    {
      kind: "list",
      style: "number",
      items: [
        "Spend company money only on costs for your work",
        "Pick the cheaper option when two options do the same job",
        "Ask your manager in writing before you spend above a limit in the table below",
        "Never approve your own expense claim",
        "Keep every receipt for six years",
      ],
    },
    { kind: "heading", level: 1, text: "Spending limits" },
    {
      kind: "table",
      columns: ["Category", "Limit without approval", "Receipt needed"],
      rows: [
        ["Travel by train or bus", "$250 per trip", "Yes"],
        ["Hotel", "$180 per night", "Yes"],
        ["Meals while travelling", "$60 per day", "Yes"],
        ["Software and subscriptions", "$50 per month", "Yes"],
        ["Office supplies", "$100 per order", "Above $25"],
      ],
      caption: "Limits are per person and include sales tax.",
    },
    { kind: "heading", level: 1, text: "How to claim" },
    {
      kind: "list",
      style: "number",
      items: [
        "Fill in the expense form within 30 days of the purchase",
        { text: "Add the project or customer the cost belongs to", level: 1 },
        { text: "Attach every receipt", level: 1 },
        "Send the form to your manager for approval",
        "Finance pays approved claims with the next monthly salary",
      ],
    },
    { kind: "heading", level: 1, text: "What the company does not pay" },
    {
      kind: "list",
      style: "bullet",
      items: ["Fines and parking tickets", "Personal travel added to a business trip", "Alcohol, unless a client meal was approved first"],
    },
    { kind: "heading", level: 2, text: "Questions" },
    { kind: "paragraph", text: "Ask the finance team. They review this policy every year in January." },
  ],
};

/** Meeting minutes: attendees, agenda items with decisions, an action list. */
const meetingMinutes = {
  lang: "en-GB",
  title: "Management meeting minutes",
  subtitle: "Tuesday 17 November 2026, 09:00 to 10:30, meeting room 2",
  font: "Arial",
  page: { size: "A4", orientation: "portrait" },
  header: "Management meeting · 17 November 2026",
  footer: "Internal",
  blocks: [
    { kind: "heading", level: 1, text: "Attendees" },
    {
      kind: "paragraph",
      text: [
        { text: "Present: ", bold: true },
        "Anna Weber (managing director, chair), Tom Price (finance), Lena Novak (sales), Raj Mehta (operations). ",
        { text: "Apologies: ", bold: true },
        "Sara Kim (people).",
      ],
    },
    { kind: "heading", level: 1, text: "1. October results" },
    {
      kind: "paragraph",
      text: "Tom presented the October figures. Revenue was 4% above plan; costs were on plan. Cash is above the minimum level for the third month in a row.",
    },
    { kind: "heading", level: 2, text: "Decision" },
    { kind: "paragraph", text: "The forecast for the year stays as it is. Tom will review it again in January." },
    { kind: "heading", level: 1, text: "2. Price list for 2027" },
    {
      kind: "paragraph",
      text: "Lena proposed a 3% price rise from 1 February 2027. Two large customers have fixed prices until March; they keep their prices until then.",
    },
    { kind: "heading", level: 2, text: "Decision" },
    { kind: "paragraph", text: "Approved. Customers get written notice by 15 December." },
    { kind: "heading", level: 1, text: "3. Warehouse move" },
    {
      kind: "paragraph",
      text: "Raj reported that the new warehouse is ready on 8 January. The move takes four days. Deliveries stop for two of them.",
    },
    {
      kind: "list",
      style: "bullet",
      items: ["Tell customers about the two days without deliveries", "Book extra staff for the move", "Check the insurance cover for stock in transit"],
    },
    { kind: "heading", level: 1, text: "Actions" },
    {
      kind: "table",
      columns: ["Action", "Owner", "Due"],
      rows: [
        ["Send the price notice to customers", "Lena Novak", "15 Dec 2026"],
        ["Review the year forecast", "Tom Price", "12 Jan 2027"],
        ["Write to customers about the delivery stop", "Raj Mehta", "4 Dec 2026"],
        ["Confirm insurance cover for the move", "Tom Price", "1 Dec 2026"],
        ["Book temporary staff for the move", "Sara Kim", "11 Dec 2026"],
      ],
    },
    { kind: "heading", level: 1, text: "Next meeting" },
    { kind: "paragraph", text: "Tuesday 15 December 2026 at 09:00." },
  ],
};

/** Open invoices: the write_csv tool input (header, rows, options). */
const invoiceList = {
  header: ["Invoice", "Customer", "Issue date", "Due date", "Amount", "Currency", "Status"],
  rows: [
    ["INV-2026-0412", "Acme Supplies Ltd", "2026-10-02", "2026-11-01", 1240.5, "USD", "Overdue"],
    ["INV-2026-0418", "Birch & Co", "2026-10-09", "2026-11-08", 830, "USD", "Overdue"],
    ["INV-2026-0425", "Cobalt Engineering", "2026-10-16", "2026-11-15", 4100, "USD", "Overdue"],
    ["INV-2026-0431", "Delta Retail Group", "2026-10-23", "2026-11-22", 2675.25, "USD", "Due today"],
    ["INV-2026-0437", "Evergreen Cafe", "2026-10-30", "2026-11-29", 312.8, "USD", "Open"],
    ["INV-2026-0442", "Fjord Logistics", "2026-11-05", "2026-12-05", 9850, "USD", "Open"],
    ["INV-2026-0447", "Granite Studios", "2026-11-12", "2026-12-12", 1500, "USD", "Open"],
    ["INV-2026-0451", "=Harbor Marine", "2026-11-16", "2026-12-16", 760, "USD", "Open"],
  ],
  bom: true,
};

/**
 * Every deterministic example. `look` lists what a reader should check in the
 * file; `brief` is the short business request the spec answers; `cover` is the
 * preview (1-based) the gallery shows.
 */
export const deterministicExamples = [
  {
    slug: "cash-flow-plan",
    type: "xlsx",
    title: "Cash flow plan, H1 2027",
    tool: "create_workbook",
    brief:
      "A small bike shop needs a six-month cash plan from January to June 2027. Opening cash is $40,000. Sales start at $52,000 and grow 4% a month; materials are 38% of sales; rent and salaries are $21,000 a month. Show closing cash for each month and a chart of it.",
    look: [
      "Blue input cells (opening cash, growth, cost share, fixed costs): change one and every month updates.",
      "Each month's sales, costs and closing cash are live formulas, not typed numbers.",
      "The totals column and the native column chart of closing cash.",
    ],
    spec: cashFlowPlan,
  },
  {
    slug: "budget-vs-actual",
    type: "xlsx",
    title: "Budget vs actual, Q3 2026",
    tool: "create_workbook",
    brief:
      "Finance wants the Q3 2026 operating costs against budget for seven cost lines, with the variance in dollars and percent, and a flag on every line where the variance is more than 5%. The threshold must be easy to change.",
    look: [
      "The flag threshold in B3 is an input; the Flag column is a formula that reads it.",
      "Conditional formatting marks flagged lines red and overspends in red text.",
      "A bar chart compares budget and actual per cost line.",
    ],
    spec: budgetVsActual,
  },
  {
    slug: "quarterly-update",
    type: "pptx",
    cover: 3,
    title: "Quarterly update, Q3 2026",
    tool: "create_deck",
    brief:
      "The owner of a bike shop presents Q3 2026 to the staff: three headline numbers, monthly bike sales against service revenue, what worked and what did not, and the next steps.",
    look: [
      "A stat slide with three large numbers and their captions.",
      "A native column chart that stays editable in PowerPoint.",
      "A two-column slide and a short bullet slide on the theme colours.",
    ],
    spec: quarterlyUpdate,
  },
  {
    slug: "board-update",
    type: "pptx",
    cover: 3,
    title: "Board update, November 2026",
    tool: "create_deck",
    brief:
      "A food producer reports to its board: results to the end of October against plan, the timeline to first production at a second plant, the main risks, and one decision the board is asked to make.",
    look: [
      "A results table with right-aligned figures.",
      "A five-step timeline from lease to first production.",
      "Bullets with one nested point, and a closing slide that states the decision.",
    ],
    spec: boardUpdate,
  },
  {
    slug: "expense-policy",
    type: "docx",
    title: "Expense policy",
    tool: "create_document",
    brief:
      "A company of 40 people needs a short expense policy: numbered rules, a table of spending limits, how to claim, and what the company does not pay.",
    look: [
      "Real Word heading styles (the navigation pane shows them).",
      "Numbered rules and a nested numbered procedure that use Word numbering.",
      "A table of limits with a header row and a caption.",
    ],
    spec: expensePolicy,
  },
  {
    slug: "meeting-minutes",
    type: "docx",
    title: "Management meeting minutes",
    tool: "create_document",
    brief:
      "Minutes of a 90-minute management meeting: who attended, three agenda items with the decision on each, and a table of actions with an owner and a due date. British English, A4.",
    look: [
      "Heading 1 for agenda items and Heading 2 for each decision.",
      "Bold run labels inside the attendee paragraph.",
      "The action table with owner and due date, on A4 paper.",
    ],
    spec: meetingMinutes,
  },
  {
    slug: "invoice-list",
    type: "csv",
    title: "Open invoices",
    tool: "write_csv",
    brief: "Export the open and overdue customer invoices to CSV for the bookkeeping system: invoice number, customer, issue and due date, amount, currency and status.",
    look: [
      "UTF-8 with a byte order mark, so Excel reads it correctly.",
      "Numbers stay numbers; dates are ISO text.",
      "The customer name that starts with '=' is written as text, so a spreadsheet does not run it as a formula.",
    ],
    spec: invoiceList,
  },
];

/**
 * Briefs for the model-made examples. They are the prompts of the fixture
 * agent's live eval (examples/fixture-agent/evals/live/files.eval.ts), in the
 * same order as its eval ids live/files/0000 to 0003.
 */
export const liveBriefs = [
  { id: "live/files/0000", type: "xlsx", tool: "create_workbook", slug: "bakery-cash-plan", title: "Bakery cash plan" },
  { id: "live/files/0001", type: "pptx", tool: "create_deck", slug: "bike-shop-q3-deck", title: "Bike shop Q3 results deck" },
  { id: "live/files/0002", type: "docx", tool: "create_document", slug: "supplier-payment-policy", title: "Supplier payment policy" },
  { id: "live/files/0003", type: "csv", tool: "write_csv", slug: "open-invoices", title: "Open invoices" },
];

/**
 * Defects seen in the rendered previews, per example slug. They go into the
 * example's README under "Known issues". The files stay unedited.
 */
export const exampleNotes = {
  "budget-vs-actual": [
    "The label in A3 (\"Flag threshold (variance % above this is flagged)\") is cut off at the edge of column A, because B3 holds a value. Label cells outside tables do not widen their column or wrap.",
    "The chart title is set large for the chart's width and wraps to two lines.",
    "In the LibreOffice render the legend lists Actual before Budget, the reverse of the series order.",
  ],
  "quarterly-update": [
    "The short accent bar under each slide title sits on the title's baseline and touches letters that go below it (the \"q\" in \"quarter\").",
    "On the two-column and bullet slides the content fills only the top half of the slide.",
  ],
  "board-update": [
    "The short accent bar under each slide title touches letters that go below the baseline.",
    "The table and bullet slides leave the lower half of the slide empty.",
  ],
  "meeting-minutes": [
    "The action table gives every column the same width, so the Action column wraps while the Due column has space left.",
    "The action table breaks after four rows and puts the last row on page 2 (the header row repeats there).",
  ],
  "bakery-cash-plan-gpt-5-4-mini": [
    "The two assumption cells use a euro format, so a 3% growth rate shows as \"€0\" and a 60% cost share as \"€1\".",
    "The monthly formulas type 1.03 and 0.6 instead of reading the assumption cells, so changing an assumption changes nothing. The tool flagged this (see the findings above); the model did not fix it.",
    "Labels in column A are cut off (\"Variable costs (60% of rev\", \"Revenue growth per mont\"): label cells outside tables do not widen their column.",
  ],
  "bike-shop-q3-deck-gpt-5-4-mini": [
    "Three plain bullet slides in a row; the tool warned about it and the model kept them.",
    "\"Strong margin held at 31%\" says the margin was held, which the brief does not say.",
    "The accent bar under each slide title touches letters that go below the baseline; bullet slides fill only the top third.",
  ],
  "open-invoices-gpt-5-4-mini": [
    "The amount 1200.50 from the brief is written as 1200.5 (sent as a number, so the trailing zero is lost).",
    "\"=Cobalt GmbH\" shows with a leading apostrophe: the formula-injection guard working as designed.",
  ],
  "bakery-cash-plan-claude-sonnet-4-6": [
    "The opening cash formulas for February to June are green, the colour for links to other sheets, though they point to the same sheet.",
    "The model's first call was rejected by the spec checks; the second call made this file.",
  ],
  "bike-shop-q3-deck-claude-sonnet-4-6": [
    "The model dated the deck 2024 (\"Q3 2024 Results\", \"October 2024\"); the brief names no year.",
    "Several facts are not in the brief: two mechanics left in Q3, supplier lead times of 4 to 8 weeks, a pay review, an apprenticeship plan, footfall on target, the point-of-sale integration. Last year's 375,000 is computed from the brief (420,000 / 1.12).",
    "\"4–8 weeks\" breaks across two lines at the dash.",
    "The second accent colour is light orange with 2.1:1 contrast on white; the tool warned about it and the model kept it.",
  ],
  "supplier-payment-policy-claude-sonnet-4-6": [
    "The policy adds rules the brief did not ask for: net 30 payment terms, a 5-day submission deadline, turnaround targets per approver, and limits on the gross amount including VAT. Review them before use.",
  ],
  "open-invoices-claude-sonnet-4-6": [
    "The amount 1200.50 from the brief is written as 1200.5 (sent as a number, so the trailing zero is lost).",
    "\"=Cobalt GmbH\" shows with a leading apostrophe: the formula-injection guard working as designed.",
  ],
  "invoice-list": [
    "The customer \"=Harbor Marine\" shows with a leading apostrophe: that is the formula-injection guard working as designed, not a typo.",
  ],
};

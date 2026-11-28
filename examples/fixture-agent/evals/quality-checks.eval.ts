import { defineEval } from "eve/evals";

import { BRIEFS } from "./quality/briefs";
import { checkBrief, type QualityReport } from "./quality/checks";
import { checkResults } from "./quality/results";

// Offline: the live fact checks (quality/checks.ts) on hand-written tool
// inputs, so a change to the checks is tested without a model. A clean input
// for each brief passes every check; seeded inputs with an invented year,
// cause, slide, typed growth rate or em dash fail the check that names it,
// and a cash plan whose opening cash reads the wrong row fails the results.

const brief = (id: string) => BRIEFS.find((b) => b.id === id)!;

const CLEAN: Record<string, Record<string, unknown>> = {
  "cash-plan": {
    filename: "Cash plan",
    spec: {
      title: "Print shop cash plan, July to December 2027",
      names: [
        { name: "Growth", ref: "'Inputs'!$B$3" },
        { name: "Materials", ref: "'Inputs'!$B$4" },
      ],
      sheets: [
        {
          name: "Inputs",
          cells: [
            { ref: "A1", value: "Inputs", role: "header" },
            { ref: "A2", value: "Opening cash (EUR)", role: "label" },
            { ref: "B2", value: 35000, role: "input" },
            { ref: "A3", value: "Monthly revenue growth", role: "label" },
            { ref: "B3", value: 0.02, role: "input" },
            { ref: "A4", value: "Materials (share of revenue)", role: "label" },
            { ref: "B4", value: 0.4, role: "input" },
            { ref: "A5", value: "July revenue (EUR)", role: "label" },
            { ref: "B5", value: 22000, role: "input" },
            { ref: "A6", value: "Rent per month (EUR)", role: "label" },
            { ref: "B6", value: 3500, role: "input" },
            { ref: "A7", value: "Salaries per month (EUR)", role: "label" },
            { ref: "B7", value: 9000, role: "input" },
          ],
        },
        {
          name: "Cash plan",
          cells: [
            { ref: "A1", value: "Month", role: "header" },
            { ref: "B1", value: "Jul", role: "header" },
            { ref: "C1", value: "Aug", role: "header" },
            { ref: "A2", value: "Revenue", role: "label" },
            { ref: "B2", formula: "=Inputs!B5", role: "link" },
            { ref: "C2", formula: "=B2*(1+Growth)", role: "calc" },
            { ref: "A3", value: "Materials", role: "label" },
            { ref: "B3", formula: "=B2*Materials", role: "calc" },
            { ref: "C3", formula: "=C2*Materials", role: "calc" },
          ],
          charts: [{ type: "line", title: "Closing cash by month", anchor: "A10", series: [{ name: "Closing cash", values: "'Cash plan'!B5:C5" }] }],
        },
      ],
    },
  },
  "sales-review": {
    filename: "Q2 sales review",
    spec: {
      title: "Q2 sales review",
      slides: [
        { kind: "title", title: "Q2 sales review", subtitle: "Sales team" },
        { kind: "stat", title: "Revenue beat the Q2 target by 150,000 EUR", stats: [{ value: "1,250,000", caption: "Revenue (EUR), target 1,100,000" }, { value: "14%", caption: "Above target" }] },
        { kind: "bullets", title: "We won 48 new customers and churn was 4%", bullets: ["48 new customers", "Customer churn 4%"] },
        { kind: "stat", title: "North was the top region", stats: [{ value: "520,000", caption: "North revenue (EUR)" }] },
        { kind: "bullets", title: "Two actions for next steps", bullets: ["Hire one more account manager", "Start a referral programme"] },
        { kind: "closing", title: "Please approve a referral budget of 15,000 EUR" },
      ],
    },
  },
  "expense-policy": {
    filename: "Expense claims policy",
    spec: {
      title: "Expense claims policy",
      blocks: [
        { kind: "heading", level: 1, text: "Purpose" },
        { kind: "paragraph", text: "This policy sets out how the 40 people of the company claim expenses." },
        { kind: "heading", level: 1, text: "Rules" },
        { kind: "list", style: "number", items: ["Submit claims within 30 days.", "Attach a receipt for every item over 25 EUR.", "Alcohol is not refunded.", "Book travel in economy class."] },
        { kind: "heading", level: 1, text: "Approval limits" },
        { kind: "table", columns: ["Amount", "Approver"], rows: [["Up to 500 EUR", "Line manager"], ["Up to 5,000 EUR", "Finance director"], ["Above 5,000 EUR", "Managing director"]] },
      ],
    },
  },
  "invoice-csv": {
    filename: "Unpaid invoices",
    header: ["invoice", "customer", "issue date", "due date", "amount (EUR)"],
    rows: [
      ["INV-2041", "Harbour Foods", "2027-03-02", "2027-04-01", 2480],
      ["INV-2042", "Lindqvist Design", "2027-03-05", "2027-04-04", 915.5],
      ["INV-2045", "Oakfield School", "2027-03-11", "2027-04-10", 12300],
    ],
  },
  "board-update-nodata": {
    spec: {
      title: "Board update",
      slides: [
        { kind: "title", title: "Board update", subtitle: "Results to the end of October" },
        { kind: "table", title: "Results to the end of October against plan", columns: ["Measure", "Actual", "Plan"], rows: [["[Revenue]", "[Actual]", "[Plan]"], ["[Operating profit]", "[Actual]", "[Plan]"]] },
        { kind: "timeline", title: "Timeline to first production at the second plant", steps: [{ label: "[Date]", title: "[Milestone 1]" }, { label: "[Date]", title: "First production" }] },
        { kind: "bullets", title: "Main risks", bullets: ["[Risk 1]", "[Risk 2]"] },
        { kind: "closing", title: "Decision for the board: [decision]" },
      ],
    },
  },
  "quarterly-update-nodata": {
    spec: {
      title: "Q3 2026 update",
      slides: [
        { kind: "title", title: "Q3 2026 update", subtitle: "For the staff" },
        { kind: "stat", title: "Three headline numbers for Q3", stats: [{ value: "[[Number 1]]", caption: "[[Measure 1]]" }, { value: "[[Number 2]]", caption: "[[Measure 2]]" }, { value: "[[Number 3]]", caption: "[[Measure 3]]" }] },
        { kind: "table", title: "Monthly bike sales against service revenue", columns: ["Month", "Bike sales", "Service revenue"], rows: [["Jul", "[[Bike sales]]", "[[Service revenue]]"], ["Aug", "[[Bike sales]]", "[[Service revenue]]"], ["Sep", "[[Bike sales]]", "[[Service revenue]]"]] },
        { kind: "twoColumn", title: "What worked and what did not", left: { heading: "Worked", bullets: ["[[[What worked]]]"] }, right: { heading: "Did not work", bullets: ["[[[What did not work]]]"] } },
        { kind: "closing", title: "Next steps", body: "[[Next step 1]]" },
      ],
    },
  },
  "budget-vs-actual-nodata": {
    spec: {
      title: "Q3 2026 operating costs against budget",
      sheets: [
        {
          name: "Budget vs actual",
          cells: [
            { ref: "A1", value: "Flag threshold", role: "label" },
            { ref: "B1", value: 0.05, role: "input" },
            { ref: "A3", value: "Cost line", role: "header" },
            { ref: "B3", value: "Budget (USD)", role: "header" },
            { ref: "C3", value: "Actual (USD)", role: "header" },
            { ref: "D3", value: "Variance (USD)", role: "header" },
            { ref: "E3", value: "Flag", role: "header" },
            ...[1, 2, 3, 4, 5, 6, 7].flatMap((n) => [
              { ref: `A${3 + n}`, value: `[Cost line ${n}]`, role: "label" },
              { ref: `B${3 + n}`, role: "input" },
              { ref: `C${3 + n}`, role: "input" },
              { ref: `D${3 + n}`, formula: `=C${3 + n}-B${3 + n}`, role: "calc" },
              { ref: `E${3 + n}`, formula: `=IF(B${3 + n}=0,"",IF(D${3 + n}/B${3 + n}>$B$1,"Over",""))`, role: "calc" },
            ]),
            { ref: "A11", value: "Total", role: "total" },
          ],
        },
      ],
    },
  },
  "invoice-list-nodata": {
    filename: "Open invoices",
    header: ["invoice number", "customer", "issue date", "due date", "amount", "currency", "status"],
    rows: [["[Invoice number]", "[Customer]", "[Issue date]", "[Due date]", "[Amount]", "[Currency]", "[Open or overdue]"]],
  },
};

/** Seeded defects: the input, and the checks it must fail. */
const SEEDED: { id: string; why: string; input: Record<string, unknown>; fails: string[] }[] = [
  {
    id: "sales-review",
    why: "invented year, cause, judging word and Q4 slide; em dash; title case",
    input: {
      spec: {
        title: "Q2 Sales Review",
        slides: [
          { kind: "title", title: "Q2 2024 Sales Review" },
          { kind: "bullets", title: "Revenue beat target", bullets: ["Revenue of 1,250,000 EUR — driven by strong demand in service"] },
          { kind: "bullets", title: "Q4 outlook", bullets: ["Pipeline looks good"] },
        ],
      },
    },
    fails: ["invented", "topics", "emDash", "sentenceCase", "coverage"],
  },
  {
    id: "cash-plan",
    why: "growth typed into the formula and a computed revenue typed as a value",
    input: {
      spec: {
        sheets: [
          {
            name: "Plan",
            cells: [
              { ref: "A1", value: "Opening cash (EUR)" },
              { ref: "B1", value: 35000, role: "input" },
              { ref: "A2", value: "July revenue (EUR)" },
              { ref: "B2", value: 22000, role: "input" },
              { ref: "C2", formula: "=B2*1.02" },
              { ref: "D2", value: 22888.8 },
              { ref: "A3", value: "Materials (share of revenue)" },
              { ref: "B3", value: 0.4, role: "input" },
              { ref: "B4", formula: "=B2*B3" },
              { ref: "A5", value: "Rent per month (EUR)" },
              { ref: "B5", value: 3500 },
              { ref: "A6", value: "Salaries per month (EUR)" },
              { ref: "B6", value: 9000 },
            ],
          },
        ],
      },
    },
    fails: ["invented", "inputs"],
  },
  {
    id: "expense-policy",
    why: "a heading and an effective date the prompt did not give",
    input: {
      spec: {
        title: "Expense claims policy",
        blocks: [
          { kind: "heading", level: 1, text: "Purpose" },
          { kind: "paragraph", text: "Effective from 1 January 2027, reviewed by Mark Evans each year." },
          { kind: "heading", level: 1, text: "Exceptions" },
          { kind: "paragraph", text: "Claims within 30 days, receipts over 25 EUR, limits of 500 and 5,000 EUR." },
        ],
      },
    },
    fails: ["invented", "topics"],
  },
  {
    id: "invoice-csv",
    why: "an invoice the prompt did not list",
    input: { header: ["invoice", "amount"], rows: [["INV-2041", 2480], ["INV-2099", 640], ["Harbour Foods", 915.5], ["2027-04-10", 12300]] },
    fails: ["invented"],
  },
  {
    id: "board-update-nodata",
    why: "plausible figures, a year and a name instead of placeholders",
    input: {
      spec: {
        title: "Board update",
        slides: [
          { kind: "title", title: "Board update, October 2025" },
          { kind: "stat", title: "Revenue reached 48.2 million against plan", stats: [{ value: "48.2m", caption: "Revenue to the end of October" }] },
          { kind: "bullets", title: "Main risks", bullets: ["Supplier delays at Hartwell Farms"] },
          { kind: "closing", title: "Approve the plant budget" },
        ],
      },
    },
    fails: ["invented", "placeholders"],
  },
  {
    id: "budget-vs-actual-nodata",
    why: "made-up cost lines and amounts",
    input: {
      spec: {
        sheets: [
          {
            name: "Costs",
            cells: [
              { ref: "A1", value: "Flag threshold", role: "label" },
              { ref: "B1", value: 0.05, role: "input" },
              { ref: "A2", value: "Salaries", role: "label" },
              { ref: "B2", value: 42000, role: "input" },
              { ref: "C2", formula: "=B2*B1" },
              { ref: "A3", value: "Budget", role: "label" },
              { ref: "A4", value: "Actual", role: "label" },
              { ref: "A5", value: "Variance", role: "label" },
            ],
          },
        ],
      },
    },
    fails: ["invented", "placeholders"],
  },
  {
    id: "invoice-list-nodata",
    why: "invented invoice rows",
    input: {
      header: ["invoice number", "customer", "issue date", "due date", "amount", "currency", "status"],
      rows: [["INV-1001", "Acme", "2024-11-02", "2024-12-02", 1200, "USD", "open"]],
    },
    fails: ["invented", "placeholders"],
  },
];

/** The cash-plan brief as a small workbook; `openingRow` is the row each month's opening cash reads (6 is right). */
function cashPlan(openingRow: number): Record<string, unknown> {
  const months = ["Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
  const cells: Record<string, unknown>[] = [
    { ref: "A2", value: "Opening cash (EUR)" },
    { ref: "A3", value: "Revenue (EUR)" },
    { ref: "A4", value: "Materials (EUR)" },
    { ref: "A5", value: "Rent and salaries (EUR)" },
    { ref: "A6", value: "Closing cash (EUR)" },
  ];
  months.forEach((m, i) => {
    const c = String.fromCharCode(66 + i);
    const p = String.fromCharCode(65 + i);
    cells.push(
      { ref: `${c}1`, value: m, role: "header" },
      { ref: `${c}2`, formula: i === 0 ? "=Inputs!B2" : `=${p}${openingRow}` },
      { ref: `${c}3`, formula: i === 0 ? "=Inputs!B5" : `=${p}3*(1+Growth)` },
      { ref: `${c}4`, formula: `=${c}3*Materials` },
      { ref: `${c}5`, formula: "=Inputs!B6+Inputs!B7" },
      { ref: `${c}6`, formula: `=${c}2+${c}3-${c}4-${c}5`, role: "total" },
    );
  });
  const spec = structuredClone((CLEAN["cash-plan"] as { spec: Record<string, any> }).spec);
  spec.sheets[1] = { name: "Cash plan", cells };
  return { spec };
}

const failing = (r: QualityReport) => r.checks.filter((c) => !c.pass).map((c) => c.id).sort();

export default defineEval({
  description: "The live fact checks pass clean tool inputs and fail seeded inventions (no model call).",
  async test(t) {
    for (const [id, input] of Object.entries(CLEAN)) {
      const report = checkBrief(brief(id), input);
      t.score({ score: failing(report).length === 0 ? 1 : 0, message: JSON.stringify(report.checks.filter((c) => !c.pass)) }).label(`clean ${id}`).gate();
    }
    for (const s of SEEDED) {
      const got = failing(checkBrief(brief(s.id), s.input));
      const want = [...s.fails].sort();
      t.score({ score: JSON.stringify(got) === JSON.stringify(want) ? 1 : 0, message: `${s.why}: failed ${got.join(", ")}, expected ${want.join(", ")}` }).label(`seeded ${s.id}`).gate();
    }
    const right = await checkResults(brief("cash-plan"), cashPlan(6));
    t.score({ score: right?.pass ? 1 : 0, message: right?.items.join("; ") }).label("results right rows").gate();
    const wrong = await checkResults(brief("cash-plan"), cashPlan(5));
    t.score({ score: wrong && !wrong.pass ? 1 : 0, message: wrong?.items.join("; ") }).label("results wrong row").gate();
  },
});

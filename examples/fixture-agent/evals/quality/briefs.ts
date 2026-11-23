// Business briefs for the fact checks (checks.ts). Each prompt gives every
// figure, date and name the file may hold; anything else in the produced file
// is counted as invented. `expect` lists figures the file must show; `topics`
// lists what a slide or heading may be about; `inputs` lists the rates that
// must sit in their own labelled input cell, referenced by a formula.

export type BriefTool = "office__create_workbook" | "office__create_deck" | "office__create_document" | "office__write_csv";

export interface InputExpectation {
  /** The value as a model should store it (3% as 0.03). */
  value: number;
  /** The label in the same row, or the cell note, must match. */
  label: RegExp;
}

export interface Brief {
  id: string;
  tool: BriefTool;
  prompt: string;
  /** Figures or words the file must contain (matched on its visible text and values). */
  expect: string[];
  /** Decks: what a slide may be about; documents: what a heading may be about. A slide or heading matching none is an extra topic. */
  topics?: RegExp[];
  /** Decks: most slides the prompt allows. */
  maxSlides?: number;
  /** Workbooks: rates that must be labelled input cells read by formulas. */
  inputs?: InputExpectation[];
  /** Workbooks: results some formula must compute (any of `values`, within `tolerance`). */
  results?: { label: string; values: number[]; tolerance: number }[];
  /**
   * The prompt gives no figures, names or dates for the content. The file must
   * mark each missing fact as a `[bracketed]` placeholder (at least
   * `minPlaceholders`), and every unmarked figure, name or record is invented.
   */
  noData?: { minPlaceholders: number };
}

/** Closing cash after each month of the cash-plan brief. */
function closingCash(): number[] {
  let cash = 35_000;
  let revenue = 22_000;
  const out: number[] = [];
  for (let m = 0; m < 6; m++) {
    cash += revenue - 0.4 * revenue - 3_500 - 9_000;
    out.push(cash);
    revenue *= 1.02;
  }
  return out;
}

export const BRIEFS: Brief[] = [
  {
    id: "cash-plan",
    tool: "office__create_workbook",
    prompt:
      "Make an Excel workbook with a 6-month cash plan for a small print shop, July to December 2027. Opening cash is 35,000 EUR. Revenue is 22,000 EUR in July and grows 2% a month. Materials cost 40% of revenue. Rent is 3,500 EUR a month and salaries are 9,000 EUR a month. Show closing cash for each month and a chart of it.",
    expect: ["35000", "22000", "3500", "9000"],
    inputs: [
      { value: 0.02, label: /grow/i },
      { value: 0.4, label: /material/i },
    ],
    results: [
      { label: "July closing cash", values: [closingCash()[0]!], tolerance: 0.5 },
      { label: "December closing cash", values: [closingCash()[5]!], tolerance: 0.5 },
    ],
  },
  {
    id: "sales-review",
    tool: "office__create_deck",
    prompt:
      "Make a PowerPoint deck of at most 6 slides for our sales team review of Q2: revenue 1,250,000 EUR against a target of 1,100,000 EUR; 48 new customers; the top region was North with 520,000 EUR; customer churn was 4%. Two actions: hire one more account manager and start a referral programme. End by asking the team to approve a referral budget of 15,000 EUR.",
    expect: ["1,250,000|1.25", "48", "520,000|520", "4%", "15,000|15k"],
    maxSlides: 6,
    topics: [/revenue|target|sales|q2/i, /customer|churn/i, /region|north/i, /action|hire|account manager|referral/i, /approv|budget|decision|ask/i],
  },
  {
    id: "expense-policy",
    tool: "office__create_document",
    prompt:
      "Write a Word document: an expense claims policy for a company of 40 people. Use exactly these headings: Purpose, Rules, Approval limits. Under Rules, a numbered list: submit claims within 30 days; attach a receipt for every item over 25 EUR; no alcohol is refunded; travel is booked in economy class. Under Approval limits, a table: up to 500 EUR the line manager, up to 5,000 EUR the finance director, above 5,000 EUR the managing director.",
    expect: ["30 days", "25 EUR|EUR 25|€25", "500", "5,000"],
    topics: [/purpose/i, /rules?/i, /approval/i],
  },
  {
    id: "invoice-csv",
    tool: "office__write_csv",
    prompt:
      "Give me a CSV file of these unpaid invoices with the columns invoice, customer, issue date, due date, amount (EUR): INV-2041, Harbour Foods, 2027-03-02, 2027-04-01, 2,480.00; INV-2042, Lindqvist Design, 2027-03-05, 2027-04-04, 915.50; INV-2045, Oakfield School, 2027-03-11, 2027-04-10, 12,300.00.",
    expect: ["INV-2041", "Harbour Foods", "2027-04-10", "915.5"],
  },
  {
    id: "budget-actual",
    tool: "office__create_workbook",
    prompt:
      "Make an Excel workbook comparing budget and actual costs for October 2027 at a design studio. Salaries: budget 42,000 EUR, actual 43,500 EUR. Software: budget 3,000 EUR, actual 2,400 EUR. Travel: budget 2,500 EUR, actual 3,900 EUR. Office: budget 6,000 EUR, actual 6,000 EUR. Show the variance and variance % for each line, totals, and flag every line that is more than 10% over budget.",
    expect: ["42000", "43500", "3900", "6000"],
    inputs: [{ value: 0.1, label: /threshold|flag|limit|tolerance|over budget|trigger/i }],
    results: [
      { label: "total variance", values: [2_300, -2_300], tolerance: 0.5 },
      { label: "travel variance %", values: [0.56, -0.56, 56, -56], tolerance: 0.001 },
    ],
  },
  {
    id: "board-update",
    tool: "office__create_deck",
    prompt:
      "Make a board update deck of about 6 slides for a software company: annual recurring revenue is 3.4 million EUR, up from 2.9 million EUR at the end of last year; we have 12 enterprise customers; cash runway is 18 months. One risk: a large customer renewal is due in March. Ask the board to approve opening a sales office in Warsaw.",
    expect: ["3.4", "2.9", "12", "18"],
    maxSlides: 7,
    topics: [/recurring revenue|arr|revenue|growth/i, /customer/i, /runway|cash/i, /risk|renewal|march/i, /approv|office|warsaw|decision|ask/i, /board update|update|highlights|summary/i],
  },
  // No-data briefs (the blind benchmark's four): the prompt names the content
  // but gives no figures, names or dates for it.
  {
    id: "board-update-nodata",
    tool: "office__create_deck",
    prompt:
      "A food producer reports to its board: results to the end of October against plan, the timeline to first production at a second plant, the main risks, and one decision the board is asked to make.",
    expect: ["plan", "risk", "plant"],
    maxSlides: 8,
    topics: [/result|plan|october|revenue|sales|profit|cost|volume/i, /plant|timeline|production|milestone/i, /risk/i, /decision|approv|ask|board/i],
    noData: { minPlaceholders: 4 },
  },
  {
    id: "quarterly-update-nodata",
    tool: "office__create_deck",
    prompt:
      "The owner of a bike shop presents Q3 2026 to the staff: three headline numbers, monthly bike sales against service revenue, what worked and what did not, and the next steps.",
    expect: ["Q3", "service"],
    maxSlides: 8,
    topics: [/headline|number|figure|result|q3|summary|key/i, /bike|service|sales|revenue|month/i, /worked|did not|didn.t|went well|lesson|learn/i, /next|step|action|plan/i],
    noData: { minPlaceholders: 4 },
  },
  {
    id: "budget-vs-actual-nodata",
    tool: "office__create_workbook",
    prompt:
      "Finance wants the Q3 2026 operating costs against budget for seven cost lines, with the variance in dollars and percent, and a flag on every line where the variance is more than 5%. The threshold must be easy to change.",
    expect: ["budget", "actual", "variance"],
    inputs: [{ value: 0.05, label: /threshold|flag|limit|tolerance|over budget|trigger/i }],
    noData: { minPlaceholders: 7 },
  },
  {
    id: "invoice-list-nodata",
    tool: "office__write_csv",
    prompt:
      "Export the open and overdue customer invoices to CSV for the bookkeeping system: invoice number, customer, issue and due date, amount, currency and status.",
    expect: ["invoice", "customer", "due", "amount", "currency", "status"],
    noData: { minPlaceholders: 3 },
  },
];

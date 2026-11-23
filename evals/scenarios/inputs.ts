// Input files for the input-file and edit scenarios. Each is built from a
// spec with the engine's own compilers (or written as text, for CSV), so the
// files are small, reproducible and hold only made-up data: no real people
// or companies. `node evals/scenarios/make-inputs.ts <dir>` writes them.

import type { DeckSpecInput, DocumentSpecInput, WorkbookSpecInput } from "@vatsonai/office-spec";

export type InputSource =
  | { format: "workbook"; filename: string; spec: WorkbookSpecInput }
  | { format: "document"; filename: string; spec: DocumentSpecInput }
  | { format: "deck"; filename: string; spec: DeckSpecInput }
  | { format: "csv"; filename: string; text: string };

const EUR = '#,##0 "EUR"';

const SALES_CSV = [
  "month,region,product,units,revenue_eur",
  "2027-01,North,Desk lamp,120,5400",
  "2027-01,South,Desk lamp,80,3600",
  "2027-01,North,Floor lamp,40,4800",
  "2027-01,South,Floor lamp,25,3000",
  "2027-02,North,Desk lamp,135,6075",
  "2027-02,South,Desk lamp,90,4050",
  "2027-02,North,Floor lamp,38,4560",
  "2027-02,South,Floor lamp,30,3600",
  "2027-03,North,Desk lamp,150,6750",
  "2027-03,South,Desk lamp,95,4275",
  "2027-03,North,Floor lamp,45,5400",
  "2027-03,South,Floor lamp,33,3960",
].join("\n");

const MONTHLY_REPORT: DocumentSpecInput = {
  lang: "en-GB",
  title: "Operations report, September 2027",
  blocks: [
    { kind: "heading", level: 1, text: "Summary" },
    { kind: "paragraph", text: "September revenue was 184,000 EUR against a plan of 170,000 EUR. Orders shipped on time rose to 96%." },
    { kind: "heading", level: 1, text: "Customers" },
    { kind: "paragraph", text: "We won 14 new business customers and lost 3. Customer complaints fell from 22 in August to 15." },
    { kind: "heading", level: 1, text: "Warehouse" },
    { kind: "paragraph", text: "The new packing line is running. Average packing time fell from 11 minutes to 7 minutes per order." },
    { kind: "heading", level: 1, text: "Issues" },
    { kind: "list", style: "bullet", items: ["Two delivery vans are due for replacement in December.", "One supplier of cartons raised prices by 8%."] },
    { kind: "heading", level: 1, text: "Next month" },
    { kind: "list", style: "bullet", items: ["Hire two warehouse staff for the year-end peak.", "Choose a second carton supplier."] },
  ],
};

const DRAFT_LETTER: DocumentSpecInput = {
  lang: "en-GB",
  title: "Letter to customers about the price change",
  blocks: [
    { kind: "paragraph", text: "Dear customer," },
    { kind: "paragraph", text: "We are writing to tell you that from 1 March 2028 our prices will go up by 6 percent. This is because of the costs of energy and transport, which has risen a lot in the last year." },
    { kind: "paragraph", text: "We know this is not good news. We will keep our free delivery for orders over 150 EUR and we will not change the price of our service plans untill the end of 2028." },
    { kind: "paragraph", text: "If you has any questions, please call our customer team on the number on your invoice." },
    { kind: "paragraph", text: "Kind regards," },
    { kind: "paragraph", text: "The customer team" },
  ],
};

const BUDGET_2028: WorkbookSpecInput = {
  locale: "en-GB",
  title: "Department budget 2028",
  sheets: [
    {
      name: "Budget",
      freeze: { rows: 1, cols: 1 },
      tables: [
        {
          name: "Budget",
          at: "A1",
          totalsRow: true,
          columns: [
            { header: "Department", width: 22 },
            { header: "Q1", numFmt: EUR, role: "input", width: 14, total: "sum" },
            { header: "Q2", numFmt: EUR, role: "input", width: 14, total: "sum" },
            { header: "Q3", numFmt: EUR, role: "input", width: 14, total: "sum" },
            { header: "Q4", numFmt: EUR, role: "input", width: 14, total: "sum" },
            { header: "Year", numFmt: EUR, role: "total", width: 16, total: "sum" },
          ],
          rows: [
            ["Sales", 48_000, 50_000, 52_000, 55_000, { formula: "SUM(B2:E2)" }],
            ["Marketing", 20_000, 22_000, 18_000, 25_000, { formula: "SUM(B3:E3)" }],
            ["Operations", 61_000, 61_000, 63_000, 64_000, { formula: "SUM(B4:E4)" }],
            ["Administration", 15_000, 15_000, 15_000, 16_000, { formula: "SUM(B5:E5)" }],
          ],
        },
      ],
    },
  ],
};

const HANDBOOK: DocumentSpecInput = {
  lang: "en-GB",
  title: "Staff handbook",
  blocks: [
    { kind: "heading", level: 1, text: "Working hours" },
    { kind: "paragraph", text: "Core hours are 10:00 to 15:00. Outside core hours you choose when you work, as long as your team knows." },
    { kind: "heading", level: 1, text: "Holidays" },
    { kind: "paragraph", text: "Everyone has 25 days of paid holiday a year, plus public holidays. Ask your manager at least two weeks before." },
    { kind: "heading", level: 1, text: "Sick leave" },
    { kind: "paragraph", text: "Tell your manager before 09:30 on the first day. From the fourth day we need a doctor's note." },
  ],
};

const PITCH_DECK: DeckSpecInput = {
  lang: "en-GB",
  title: "Greenleaf Cleaning: partner pitch",
  slides: [
    { kind: "title", title: "Greenleaf Cleaning", subtitle: "Office cleaning with no harsh chemicals" },
    { kind: "bullets", title: "What we do", bullets: ["Daily and weekly office cleaning", "Only plant-based cleaning products", "Same team at each site"] },
    {
      kind: "stat",
      title: "Our numbers this year",
      stats: [
        { value: "65", caption: "Offices cleaned every week" },
        { value: "98%", caption: "Contracts renewed" },
        { value: "4.6", caption: "Average client rating out of 5" },
      ],
    },
    { kind: "bullets", title: "Why partner with us", bullets: ["Lower cost than in-house cleaning", "Monthly quality checks", "One contact person"] },
    { kind: "closing", title: "Let us clean your offices", subtitle: "Contact our sales team" },
  ],
};

const SUPPLIER_TEMPLATE: DocumentSpecInput = {
  lang: "en-GB",
  title: "Supplier onboarding form",
  blocks: [
    { kind: "paragraph", text: "Supplier name: [[Supplier name]]" },
    { kind: "paragraph", text: "Registered address: [[Registered address]]" },
    { kind: "paragraph", text: "VAT number: [[VAT number]]" },
    { kind: "paragraph", text: "Contact person: [[Contact person]]" },
    { kind: "paragraph", text: "Contact e-mail: [[Contact e-mail]]" },
    { kind: "paragraph", text: "Payment terms: [[Payment terms]]" },
    { kind: "paragraph", text: "Start date: [[Start date]]" },
    { kind: "heading", level: 1, text: "Agreement" },
    { kind: "paragraph", text: "The supplier confirms that the details above are correct and will tell us of any change within 14 days." },
  ],
};

const ORDERS: WorkbookSpecInput = {
  locale: "en-GB",
  title: "Open orders",
  sheets: [
    {
      name: "Orders",
      freeze: { rows: 1, cols: 1 },
      tables: [
        {
          name: "Orders",
          at: "A1",
          totalsRow: true,
          columns: [
            { header: "Order", width: 12 },
            { header: "Customer", width: 22 },
            { header: "Quantity", numFmt: "#,##0", role: "input", width: 10, total: "sum" },
            { header: "Unit price", numFmt: '#,##0.00 "EUR"', role: "input", width: 14, total: "none" },
            { header: "Amount", numFmt: '#,##0.00 "EUR"', role: "calc", width: 16, total: "sum" },
          ],
          rows: [
            ["SO-1001", "Northwind Bakery", 40, 12.5, { formula: "C2*D2" }],
            ["SO-1002", "Riverside Gym", 15, 48, { formula: "C3*D3" }],
            ["SO-1003", "Maple Dental", 8, 120, { formula: "C4*D4" }],
          ],
        },
      ],
    },
  ],
};

const WEB_TRAFFIC: WorkbookSpecInput = {
  locale: "en-GB",
  title: "Website visits and sign-ups",
  sheets: [
    {
      name: "Monthly",
      tables: [
        {
          name: "Monthly",
          at: "A1",
          columns: [
            { header: "Month", width: 10 },
            { header: "Visits", numFmt: "#,##0", role: "input", width: 12 },
            { header: "Sign-ups", numFmt: "#,##0", role: "input", width: 12 },
          ],
          rows: [
            ["Jan", 12_400, 310],
            ["Feb", 13_100, 342],
            ["Mar", 15_800, 401],
            ["Apr", 14_900, 388],
            ["May", 17_200, 455],
            ["Jun", 18_600, 497],
          ],
        },
      ],
      charts: [
        {
          type: "column",
          title: "Website visits per month",
          anchor: "E2",
          widthCols: 8,
          heightRows: 15,
          categories: "'Monthly'!$A$2:$A$7",
          series: [{ name: "Visits", values: "'Monthly'!$B$2:$B$7" }],
          legend: "none",
        },
      ],
    },
  ],
};

const HU_PRICES: WorkbookSpecInput = {
  locale: "hu-HU",
  title: "Árlista 2028",
  sheets: [
    {
      name: "Árlista",
      freeze: { rows: 1, cols: 1 },
      tables: [
        {
          name: "Arlista",
          at: "A1",
          columns: [
            { header: "Termék", width: 26 },
            { header: "Nettó ár", numFmt: '#,##0 "Ft"', role: "input", width: 14 },
            { header: "ÁFA", numFmt: "0%", role: "input", width: 8 },
            { header: "Bruttó ár", numFmt: '#,##0 "Ft"', role: "calc", width: 14 },
          ],
          rows: [
            ["Irodai szék", 42_000, 0.27, { formula: "B2*(1+C2)" }],
            ["Íróasztal", 68_000, 0.27, { formula: "B3*(1+C3)" }],
            ["Iratszekrény", 55_000, 0.27, { formula: "B4*(1+C4)" }],
            ["Asztali lámpa", 9_900, 0.27, { formula: "B5*(1+C5)" }],
          ],
        },
      ],
    },
  ],
};

export const INPUTS: Record<string, InputSource> = {
  "sales-q1": { format: "csv", filename: "sales-q1-2027.csv", text: `${SALES_CSV}\n` },
  "ops-report": { format: "document", filename: "operations-report-september.docx", spec: MONTHLY_REPORT },
  "draft-letter": { format: "document", filename: "price-change-letter-draft.docx", spec: DRAFT_LETTER },
  "budget-2028": { format: "workbook", filename: "department-budget-2028.xlsx", spec: BUDGET_2028 },
  handbook: { format: "document", filename: "staff-handbook.docx", spec: HANDBOOK },
  "pitch-deck": { format: "deck", filename: "partner-pitch.pptx", spec: PITCH_DECK },
  "supplier-template": { format: "document", filename: "supplier-onboarding-form.docx", spec: SUPPLIER_TEMPLATE },
  orders: { format: "workbook", filename: "open-orders.xlsx", spec: ORDERS },
  "web-traffic": { format: "workbook", filename: "website-visits.xlsx", spec: WEB_TRAFFIC },
  "hu-prices": { format: "workbook", filename: "arlista-2028.xlsx", spec: HU_PRICES },
};

/** Builds one input file's bytes with the engine's compilers. */
export async function buildInput(source: InputSource): Promise<Uint8Array> {
  if (source.format === "csv") return new TextEncoder().encode(source.text);
  const compile = await import("@vatsonai/office-compile");
  const result =
    source.format === "workbook"
      ? await compile.buildWorkbook(source.spec)
      : source.format === "document"
        ? await compile.buildDocument(source.spec)
        : await compile.buildDeck(source.spec);
  if (!result.ok) throw new Error(`${source.filename}: ${"feedback" in result ? String(result.feedback) : "rejected"}`);
  return result.bytes;
}

export const MEDIA_TYPES: Record<string, string> = {
  xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  docx: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  pptx: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
  csv: "text/csv",
};

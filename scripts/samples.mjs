// Sample files for the README and the docs: a workbook, a deck, a document and
// a contract with its redline, compiled with the built packages and rendered
// to PNG with LibreOffice and Poppler, then framed by scripts/preview-image.py
// (python3 with Pillow). hero.png and redline.png are composed from them.
// Usage: pnpm build && pnpm samples
// Writes docs/assets/samples/<name>-<page>.png, hero.png, redline.png and
// docs/assets/samples/files/<name>.<ext>.
// The specs are fixed; the Office files carry the build time in their
// properties, so their bytes change from run to run, the pictures do not.

import { execFileSync } from "node:child_process";
import { mkdir, readdir, rm, writeFile } from "node:fs/promises";
import { fileURLToPath } from "node:url";

const root = fileURLToPath(new URL("..", import.meta.url));
const { buildDeck, buildDocument, buildWorkbook } = await import(`${root}packages/office-compile/dist/index.js`);
const { findOfficeTools, renderToPngs } = await import(`${root}packages/office-render/dist/index.js`);
const { editDocument } = await import(`${root}packages/office-edit/dist/index.js`);
const { officePlaybooks } = await import(`${root}packages/office-tools/dist/index.js`);

const months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun"];
const cols = ["B", "C", "D", "E", "F", "G"];
const money = '"$"#,##0';

/** A six-month cash plan: inputs, live formulas, a totals column and a chart. */
const cashFlow = {
  locale: "en-US",
  title: "Cash flow plan H1 2027",
  styles: [
    { id: "title", bold: true, fontSize: 14 },
    { id: "head", bold: true, fill: "1F3A5F", fontColor: "FFFFFF", align: "right" },
    { id: "headLeft", bold: true, fill: "1F3A5F", fontColor: "FFFFFF" },
    { id: "usd", numFmt: money },
    { id: "pct", numFmt: "0%" },
    { id: "total", bold: true, numFmt: money, border: "top" },
  ],
  sheets: [
    {
      name: "Cash flow",
      freeze: { rows: 7, cols: 1 },
      columns: [
        { col: "A", width: 24 },
        ...cols.map((col) => ({ col, width: 11 })),
        { col: "H", width: 12 },
      ],
      cells: [
        { ref: "A1", value: "Cash flow plan, January to June 2027", style: "title" },
        { ref: "A3", value: "Opening cash", role: "label" },
        { ref: "B3", value: 40_000, role: "input", style: "usd", note: "Bank balance on 31 December 2026" },
        { ref: "A4", value: "Monthly growth in sales", role: "label" },
        { ref: "B4", value: 0.04, role: "input", style: "pct" },
        { ref: "A5", value: "Rent and salaries per month", role: "label" },
        { ref: "B5", value: 21_000, role: "input", style: "usd" },
        { ref: "A7", value: "Month", style: "headLeft" },
        ...cols.map((col, i) => ({ ref: `${col}7`, value: `${months[i]} 2027`, style: "head" })),
        { ref: "H7", value: "Total", style: "head" },
        { ref: "A8", value: "Sales", role: "label" },
        { ref: "B8", value: 52_000, role: "input", style: "usd" },
        ...cols.slice(1).map((col, i) => ({ ref: `${col}8`, formula: `=${cols[i]}8*(1+$B$4)`, role: "calc", style: "usd" })),
        { ref: "A9", value: "Materials (38% of sales)", role: "label" },
        ...cols.map((col) => ({ ref: `${col}9`, formula: `=-${col}8*0.38`, role: "calc", style: "usd" })),
        { ref: "A10", value: "Rent and salaries", role: "label" },
        ...cols.map((col) => ({ ref: `${col}10`, formula: "=-$B$5", role: "calc", style: "usd" })),
        { ref: "A11", value: "Net cash flow", role: "label", style: { bold: true } },
        ...cols.map((col) => ({ ref: `${col}11`, formula: `=SUM(${col}8:${col}10)`, role: "calc", style: "total" })),
        { ref: "A12", value: "Closing cash", role: "label", style: { bold: true } },
        { ref: "B12", formula: "=$B$3+B11", role: "calc", style: "total" },
        ...cols.slice(1).map((col, i) => ({ ref: `${col}12`, formula: `=${cols[i]}12+${col}11`, role: "calc", style: "total" })),
        ...[8, 9, 10, 11].map((r) => ({ ref: `H${r}`, formula: `=SUM(B${r}:G${r})`, role: "calc", style: r === 11 ? "total" : "usd" })),
      ],
      charts: [
        {
          type: "column",
          title: "Closing cash by month",
          anchor: "A14",
          widthCols: 12,
          heightRows: 15,
          categories: "'Cash flow'!$B$7:$G$7",
          series: [{ name: "Closing cash", values: "'Cash flow'!$B$12:$G$12", color: "1F4E79" }],
          yAxis: { numFmt: money },
          legend: "none",
        },
      ],
    },
  ],
};

/** A five-slide quarterly update: title, KPIs, chart with key figures, next steps, close. */
const deck = {
  lang: "en-US",
  title: "Q3 update",
  company: "Harbor Bikes",
  theme: { colors: { accent: "1F4E79", accent2: "D97706" } },
  footer: "Harbor Bikes · Q3 update",
  slides: [
    { kind: "title", title: "Q3 update", subtitle: "Sales, service and the plan to spring" },
    {
      kind: "kpis",
      title: "A better quarter, carried by service",
      items: [
        { value: "$242k", label: "Revenue in Q3", delta: "+9%", trend: "up" },
        { value: "47%", label: "Share of revenue from service", delta: "+11 pt", trend: "up" },
        { value: "31%", label: "Gross margin", delta: "-2 pt", trend: "down" },
        { value: "4.8", label: "Average customer rating out of 5", delta: "+0.2", trend: "up" },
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
        showValues: true,
      },
      stats: [
        { value: "+35%", caption: "Service, Sep vs Jul" },
        { value: "-19%", caption: "Bike sales, Sep vs Jul" },
      ],
    },
    {
      kind: "cards",
      title: "Next steps",
      layout: "list",
      cards: [
        { title: "Hire a second mechanic", body: "Brings repair waiting time back under three days.", fields: [{ label: "Owner", value: "Maya (store lead)" }, { label: "Due", value: "1 Nov 2026" }] },
        { title: "Move the service desk to the front of the store", body: "Customers find it without asking; frees the back room for stock.", fields: [{ label: "Owner", value: "Leo (operations)" }, { label: "Due", value: "15 Dec 2026" }] },
        { title: "Agree the spring order with two suppliers", body: "Order 20% fewer bikes and more parts than last spring.", fields: [{ label: "Owner", value: "Sam (owner)" }, { label: "Due", value: "31 Jan 2027" }] },
      ],
    },
    { kind: "closing", title: "Questions and ideas", subtitle: "Send ideas for the spring plan to Sam by 30 November." },
  ],
};

/** A short policy: headings, a numbered procedure and a table of limits. */
const policy = {
  lang: "en-US",
  title: "Expense policy",
  subtitle: "How to spend, approve and claim company money",
  page: { size: "Letter", orientation: "portrait" },
  header: "Expense policy",
  footer: "Internal · Version 1.0",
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
    { kind: "heading", level: 1, text: "Spending limits" },
    {
      kind: "paragraph",
      text: "Spend within these limits without asking first. Above a limit, ask your manager in writing before you buy.",
    },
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
    },
    { kind: "heading", level: 1, text: "How to claim" },
    {
      kind: "list",
      style: "number",
      items: [
        "Keep the receipt, on paper or as a photo",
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

/** The contract playbook's example and its redline, with the placeholders filled in. */
const contractPlaybook = officePlaybooks().find((p) => p.name === "contract-redline");
const FILL = {
  "[[Client name]]": "Harbor Bikes LLC",
  "[[Supplier name]]": "Ledger & Co",
  "[[Date]]": "1 December 2026",
  "[[Start date]]": "1 January 2027",
  "[[Monthly fee, USD]]": "USD 1,200",
};
const fill = (value) => JSON.parse(JSON.stringify(value).replace(/\[\[[^\]]+\]\]/g, (m) => FILL[m] ?? m));
const contract = fill(contractPlaybook.example.spec);
// The new clause 5 moves "Ending the agreement" to clause 6; the redline
// also fixes the reference to it in clause 1.
const redlinePlan = fill(contractPlaybook.edit.plan);
redlinePlan.ops.push({ op: "replace_text", find: "ends it under clause 5", replace: "ends it under clause 6" });

const DPI = 150;
const MAX_WIDTH = 1600;
const image = (...args) => execFileSync("python3", [`${root}scripts/preview-image.py`, ...args]);

const outDir = `${root}docs/assets/samples`;
const fileDir = `${outDir}/files`;

const tools = findOfficeTools();
if (!tools) {
  console.error("samples: LibreOffice (soffice) and Poppler (pdftoppm) are needed to render the pictures");
  process.exit(1);
}

await mkdir(fileDir, { recursive: true });
for (const name of await readdir(outDir)) if (name.endsWith(".png")) await rm(`${outDir}/${name}`);

const jobs = [
  { name: "cash-flow", ext: "xlsx", frame: "sheet", build: () => buildWorkbook(cashFlow) },
  { name: "q3-update", ext: "pptx", frame: "slide", build: () => buildDeck(deck, { render: "never" }) },
  { name: "expense-policy", ext: "docx", frame: "page", build: () => buildDocument(policy) },
  { name: "services-agreement", ext: "docx", frame: "page", build: () => buildDocument(contract) },
  {
    name: "services-agreement-redline",
    ext: "docx",
    frame: "page",
    build: async () => {
      const base = await buildDocument(contract);
      return base.ok ? editDocument(base.bytes, redlinePlan) : base;
    },
  },
];

let failed = false;
for (const job of jobs) {
  const result = await job.build();
  if (!result.ok) {
    console.error(`${job.name}: ${result.feedback ?? JSON.stringify(result)}`);
    failed = true;
    continue;
  }
  await writeFile(`${fileDir}/${job.name}.${job.ext}`, result.bytes);
  const { pages } = await renderToPngs(result.bytes, job.ext, { tools, dpi: DPI });
  const paths = [];
  for (const [i, png] of pages.entries()) {
    paths.push(`${outDir}/${job.name}-${i + 1}.png`);
    await writeFile(paths.at(-1), png);
  }
  // A sheet or page is cropped to its content; every picture gets a thin border.
  image("frame", job.frame, String(MAX_WIDTH), ...paths);
  console.log(`${job.name}.${job.ext}: ${pages.length} page(s)${result.feedback ? `\n  findings: ${result.feedback.replaceAll("\n", "\n  ")}` : ""}`);
}
if (failed) process.exit(1);

// The README picture: a sheet, a slide and the top of a document page, side by side.
image("strip", `${outDir}/hero.png`, "900", `${outDir}/cash-flow-1.png`, `${outDir}/q3-update-3.png`, `${outDir}/expense-policy-1.png@1.15`);
// An edit: the agreement before and after the redline, tracked changes visible.
image("strip", `${outDir}/redline.png`, "900", `${outDir}/services-agreement-1.png`, `${outDir}/services-agreement-redline-1.png`);
console.log("hero.png, redline.png");

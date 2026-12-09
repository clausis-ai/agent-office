// Playbooks for workbooks: a financial model, a data analysis, a tracker and
// edits to a workbook the person gave you.

import type { WorkbookSpecInput } from "@vatsonai/office-spec";

import type { Playbook } from "./types";

const MONTHS = 12;
const COLS = "BCDEFGHIJKLM".split("");
const LAST = COLS[MONTHS - 1];

/** One model row: a label in A and a formula per month column. */
function row(r: number, label: string, formula: (col: string, prev: string | undefined) => string, numFmt: string, role: "calc" | "total" | "header" = "calc") {
  return [
    { ref: `A${r}`, value: label, role: role === "header" ? ("header" as const) : role === "total" ? ("total" as const) : ("label" as const) },
    ...COLS.map((col, i) => ({ ref: `${col}${r}`, formula: formula(col, COLS[i - 1]), role, style: { numFmt } })),
  ];
}

const USD = "currency:USD:0";

const FINANCIAL_MODEL: WorkbookSpecInput = {
  locale: "en-US",
  title: "Subscription plan, 12 months",
  names: [
    { name: "StartMonth", ref: "'Inputs'!$B$4" },
    { name: "StartCustomers", ref: "'Inputs'!$B$5" },
    { name: "NewPerMonth", ref: "'Inputs'!$B$6" },
    { name: "Churn", ref: "'Inputs'!$B$7" },
    { name: "Price", ref: "'Inputs'!$B$8" },
    { name: "ServeShare", ref: "'Inputs'!$B$9" },
    { name: "FixedCosts", ref: "'Inputs'!$B$10" },
    { name: "OpeningCash", ref: "'Inputs'!$B$11" },
  ],
  sheets: [
    {
      name: "Summary",
      title: false,
      columns: [
        { col: "A", width: 34 },
        { col: "B", width: 16 },
      ],
      cells: [
        { ref: "A1", value: "Subscription plan, 12 months: summary", role: "header" },
        { ref: "A2", value: "Every figure comes from the Model sheet; change the blue cells on Inputs.", role: "note" },
        { ref: "A4", value: "Customers at the end of month 12", role: "label" },
        { ref: "B4", formula: `=Model!${LAST}8`, role: "link", style: { numFmt: "#,##0" } },
        { ref: "A5", value: "Revenue over 12 months (USD)", role: "label" },
        { ref: "B5", formula: "=Model!N10", role: "link", style: { numFmt: USD } },
        { ref: "A6", value: "Net cash flow over 12 months (USD)", role: "label" },
        { ref: "B6", formula: "=Model!N13", role: "link", style: { numFmt: USD } },
        { ref: "A7", value: "Lowest closing cash (USD)", role: "label" },
        { ref: "B7", formula: `=MIN(Model!B16:${LAST}16)`, role: "calc", style: { numFmt: USD } },
      ],
      charts: [
        {
          type: "column",
          title: "Revenue by month (USD)",
          anchor: "D3",
          widthCols: 9,
          heightRows: 16,
          categories: `Model!$B$4:$${LAST}$4`,
          series: [{ name: "Revenue", values: `Model!$B$10:$${LAST}$10` }],
          yAxis: { numFmt: USD },
          legend: "none",
        },
      ],
    },
    {
      name: "Inputs",
      title: false,
      columns: [
        { col: "A", width: 40 },
        { col: "B", width: 14 },
      ],
      cells: [
        { ref: "A1", value: "Inputs", role: "header" },
        { ref: "A2", value: "Blue cells are the assumptions; the model and the summary update when you change them.", role: "note" },
        { ref: "A4", value: "First month", role: "label" },
        { ref: "B4", value: "2027-01-01", role: "input", style: { numFmt: "mmm yyyy" } },
        { ref: "A5", value: "Customers at the start", role: "label" },
        { ref: "B5", value: 120, role: "input", style: { numFmt: "#,##0" } },
        { ref: "A6", value: "New customers per month", role: "label" },
        { ref: "B6", value: 15, role: "input", style: { numFmt: "#,##0" } },
        { ref: "A7", value: "Customers who leave each month (share)", role: "label" },
        { ref: "B7", value: 0.02, role: "input", style: { numFmt: "0.0%" } },
        { ref: "A8", value: "Price per customer per month (USD)", role: "label" },
        { ref: "B8", value: 49, role: "input", style: { numFmt: USD } },
        { ref: "A9", value: "Cost to serve (share of revenue)", role: "label" },
        { ref: "B9", value: 0.18, role: "input", style: { numFmt: "0%" } },
        { ref: "A10", value: "Fixed costs per month (USD)", role: "label" },
        { ref: "B10", value: 6500, role: "input", style: { numFmt: USD } },
        { ref: "A11", value: "Opening cash (USD)", role: "label" },
        { ref: "B11", value: 25000, role: "input", style: { numFmt: USD } },
      ],
      validations: [{ range: "B7", type: "decimal", min: 0, max: 1, error: "A share between 0% and 100%" }],
    },
    {
      name: "Model",
      title: false,
      freeze: { rows: 4, cols: 1 },
      columns: [{ col: "A", width: 30 }, ...COLS.map((col) => ({ col, width: 11 })), { col: "N", width: 13 }],
      cells: [
        { ref: "A1", value: "Monthly model", role: "header" },
        { ref: "A2", value: "Costs are negative. Net cash flow = revenue + cost to serve + fixed costs.", role: "note" },
        ...row(4, "Month", (_col, prev) => (prev ? `=EDATE(${prev}4,1)` : "=StartMonth"), "mmm yy", "header"),
        { ref: "N4", value: "Total", role: "header" },
        ...row(5, "Customers at the start", (_col, prev) => (prev ? `=${prev}8` : "=StartCustomers"), "#,##0"),
        ...row(6, "New customers", () => "=NewPerMonth", "#,##0"),
        ...row(7, "Customers who leave", (col) => `=-ROUND(${col}5*Churn,0)`, "#,##0"),
        ...row(8, "Customers at the end", (col) => `=SUM(${col}5:${col}7)`, "#,##0", "total"),
        ...row(10, "Revenue (USD)", (col) => `=${col}8*Price`, USD),
        { ref: "N10", formula: `=SUM(B10:${LAST}10)`, role: "calc", style: { numFmt: USD } },
        ...row(11, "Cost to serve (USD)", (col) => `=-${col}10*ServeShare`, USD),
        { ref: "N11", formula: `=SUM(B11:${LAST}11)`, role: "calc", style: { numFmt: USD } },
        ...row(12, "Fixed costs (USD)", () => "=-FixedCosts", USD),
        { ref: "N12", formula: `=SUM(B12:${LAST}12)`, role: "calc", style: { numFmt: USD } },
        ...row(13, "Net cash flow (USD)", (col) => `=SUM(${col}10:${col}12)`, USD, "total"),
        { ref: "N13", formula: `=SUM(B13:${LAST}13)`, role: "total", style: { numFmt: USD } },
        ...row(15, "Opening cash (USD)", (_col, prev) => (prev ? `=${prev}16` : "=OpeningCash"), USD),
        ...row(16, "Closing cash (USD)", (col) => `=${col}15+${col}13`, USD, "total"),
      ],
      conditionalFormats: [{ range: `B16:${LAST}16`, rule: { type: "cellIs", operator: "lt", value: 0 }, style: { fontColor: "C00000", bold: true } }],
    },
  ],
};

const REGIONS = ["North", "South", "East", "West"];
const PRODUCTS = ["Starter", "Team", "Business"];

/** Fixed, made-up order lines for the example: no randomness, so the file is the same on every build. */
const ORDERS = Array.from({ length: 24 }, (_, i) => {
  const day = String(1 + ((i * 7) % 28)).padStart(2, "0");
  const month = String(1 + (i % 3)).padStart(2, "0");
  return [`2027-${month}-${day}`, REGIONS[i % 4] as string, PRODUCTS[i % 3] as string, 1 + ((i * 5) % 9), [29, 79, 199][i % 3] as number];
});

const DATA_ROWS = ORDERS.length;
const DATA_END = DATA_ROWS + 4; // header in row 4

const DATA_ANALYSIS: WorkbookSpecInput = {
  locale: "en-US",
  title: "Orders, January to March 2027",
  sheets: [
    {
      name: "Summary",
      title: false,
      columns: [
        { col: "A", width: 16 },
        { col: "B", width: 12 },
        { col: "C", width: 16 },
        { col: "D", width: 14 },
      ],
      cells: [
        { ref: "A1", value: "Orders by region, January to March 2027", role: "header" },
        { ref: "A2", value: "Totals are SUMIFS over the Orders sheet; add rows there and they update.", role: "note" },
        { ref: "A4", value: "Region", role: "header" },
        { ref: "B4", value: "Orders", role: "header" },
        { ref: "C4", value: "Revenue (USD)", role: "header" },
        { ref: "D4", value: "Share", role: "header" },
        ...REGIONS.flatMap((region, i) => {
          const r = 5 + i;
          return [
            { ref: `A${r}`, value: region, role: "label" as const },
            { ref: `B${r}`, formula: `=COUNTIFS(Orders!$B$5:$B$${DATA_END},A${r})`, role: "calc" as const, style: { numFmt: "#,##0" } },
            { ref: `C${r}`, formula: `=SUMIFS(Orders!$F$5:$F$${DATA_END},Orders!$B$5:$B$${DATA_END},A${r})`, role: "calc" as const, style: { numFmt: USD } },
            { ref: `D${r}`, formula: `=IF($C$9=0,0,C${r}/$C$9)`, role: "calc" as const, style: { numFmt: "0%" } },
          ];
        }),
        { ref: "A9", value: "Total", role: "total" },
        { ref: "B9", formula: "=SUM(B5:B8)", role: "total", style: { numFmt: "#,##0" } },
        { ref: "C9", formula: "=SUM(C5:C8)", role: "total", style: { numFmt: USD } },
        { ref: "D9", formula: "=SUM(D5:D8)", role: "total", style: { numFmt: "0%" } },
      ],
      conditionalFormats: [{ range: "C5:C8", rule: { type: "dataBar", color: "5B9BD5" } }],
      charts: [
        {
          type: "bar",
          title: "Revenue by region (USD)",
          anchor: "F3",
          widthCols: 8,
          heightRows: 14,
          categories: "Summary!$A$5:$A$8",
          series: [{ name: "Revenue", values: "Summary!$C$5:$C$8" }],
          yAxis: { numFmt: USD },
          legend: "none",
        },
      ],
    },
    {
      name: "Orders",
      title: false,
      freeze: { rows: 4, cols: 0 },
      cells: [
        { ref: "A1", value: "Order lines", role: "header" },
        { ref: "A2", value: "One row per order line. Amount = units x unit price.", role: "note" },
      ],
      tables: [
        {
          name: "Orders",
          at: "A4",
          banded: true,
          columns: [
            { header: "Date", numFmt: "yyyy-mm-dd", width: 12 },
            { header: "Region", width: 10 },
            { header: "Product", width: 12 },
            { header: "Units", numFmt: "#,##0", role: "input", width: 8 },
            { header: "Unit price (USD)", numFmt: USD, role: "input", width: 16 },
            { header: "Amount (USD)", numFmt: USD, role: "calc", width: 14 },
          ],
          rows: ORDERS.map((o, i) => [...o, { formula: `D${5 + i}*E${5 + i}` }]),
        },
      ],
    },
  ],
};

const TASKS: [string, string, string, string][] = [
  ["Sign the lease", "Facilities", "2027-02-15", "Done"],
  ["Order furniture", "Facilities", "2027-03-01", "In progress"],
  ["Move the network", "IT", "2027-03-10", "Not started"],
  ["Tell customers the new address", "Marketing", "2027-03-20", "Not started"],
  ["Hand back the old keys", "Facilities", "2027-03-31", "Not started"],
];

const TRACKER: WorkbookSpecInput = {
  locale: "en-US",
  title: "Office move tracker",
  sheets: [
    {
      name: "Tasks",
      title: false,
      freeze: { rows: 4, cols: 0 },
      cells: [
        { ref: "A1", value: "Office move tracker", role: "header" },
        { ref: "A2", value: "Pick a status from the list. A late task turns red; the counts on the right update.", role: "note" },
        { ref: "G4", value: "Status", role: "header" },
        { ref: "H4", value: "Tasks", role: "header" },
        ...["Not started", "In progress", "Done"].flatMap((s, i) => [
          { ref: `G${5 + i}`, value: s, role: "label" as const },
          { ref: `H${5 + i}`, formula: `=COUNTIFS($D$5:$D$${4 + TASKS.length},G${5 + i})`, role: "calc" as const, style: { numFmt: "#,##0" } },
        ]),
        { ref: "G8", value: "Late", role: "label" },
        { ref: "H8", formula: `=COUNTIFS($E$5:$E$${4 + TASKS.length},"Late")`, role: "calc", style: { numFmt: "#,##0" } },
      ],
      tables: [
        {
          name: "Tasks",
          at: "A4",
          banded: true,
          columns: [
            { header: "Task", width: 32 },
            { header: "Owner", width: 14 },
            { header: "Due", numFmt: "yyyy-mm-dd", width: 12 },
            { header: "Status", width: 14, role: "input" },
            { header: "Flag", width: 8, role: "calc" },
          ],
          rows: TASKS.map((t, i) => [...t, { formula: `IF(AND(D${5 + i}<>"Done",C${5 + i}<TODAY()),"Late","")` }]),
        },
      ],
      validations: [{ range: `D5:D${4 + TASKS.length}`, type: "list", values: ["Not started", "In progress", "Done"], error: "Pick a status from the list" }],
      conditionalFormats: [
        { range: `A5:E${4 + TASKS.length}`, rule: { type: "formula", formula: '=$E5="Late"' }, style: { fontColor: "C00000" } },
        { range: `A5:E${4 + TASKS.length}`, rule: { type: "formula", formula: '=$D5="Done"' }, style: { fontColor: "7F7F7F" } },
      ],
    },
  ],
};

export const EXCEL_PLAYBOOKS: Playbook[] = [
  {
    name: "financial-model",
    skill: "office-excel",
    title: "A financial model or forecast",
    when: "A forecast, budget, business plan, cash plan, pricing model or anything where numbers follow from assumptions over time.",
    body: `A good model lets the person change one assumption and see every figure
move. Nothing in it is typed twice.

## Sheets, in this order

1. **Summary**: the 3-6 figures the person asked about, each a link to the
   model, and one chart of the main trend. Someone who reads only this sheet
   gets the answer.
2. **Inputs**: every assumption in its own labelled cell (role \`input\`), unit
   in the label, a source in the cell \`note\` when the person gave one. Name
   the cells (\`names\`) and use the names in formulas: \`=B8*Price\` reads
   better than \`=B8*Inputs!$B$8\`.
3. **Model**: time across the columns, one line per row, in the order money
   flows: volumes, revenue, costs, result, cash.
4. **Data** (only when there is raw data): a \`table\`, not loose cells.

## Building the model sheet

- The first month is an input; each later month is \`=EDATE(prev,1)\` with a
  date format (\`mmm yy\`). Never type twelve month labels.
- A balance that carries over (customers, cash, stock, debt) opens with the
  previous column's closing value: \`C15 = B16\`. Only the first column reads
  an input.
- Pick one sign rule and say it in the sheet note: costs negative and every
  result a \`SUM\`, or costs positive and the result \`revenue - costs\`.
- Add a \`Total\` column for flows (revenue, costs, cash flow), never for
  balances (closing cash, customers at the end).
- Excel functions over hand-built maths: \`PMT\`, \`IPMT\` and \`PPMT\` for a loan,
  \`NPV\` and \`IRR\` for an investment, \`SUMIFS\` for totals by group, \`EDATE\`
  for months, \`ROUND\` where people are counted.
- Mark the result the reader must watch: a \`cellIs\` rule that turns closing
  cash red below zero.

## Scenarios

When the person asks for cases (low, base, high), put the three values of
each changing assumption side by side on Inputs, add a case cell with a
\`list\` validation, and let one column pick the live value:
\`=INDEX(C5:E5,MATCH($B$3,$C$4:$E$4,0))\`. The model reads only that column.

## Before you deliver

- Read the computed values in the tool result row by row. Opening cash in
  month 2 must equal closing cash in month 1; customers at the end must be
  start + new - leaving.
- Recompute one month by hand from the inputs. If it differs, a formula reads
  the wrong cell.
- No figure the person did not give: an assumption they left out is a
  placeholder input (\`[[Monthly churn, %]]\`) and you list it in your reply.
- Preview the file and fix every ERROR and WARN.`,
    example: { tool: "create_workbook", filename: "subscription-plan", spec: FINANCIAL_MODEL },
  },
  {
    name: "data-analysis",
    skill: "office-excel",
    title: "Analysing a list of records",
    when: "Sales, orders, expenses, survey answers, logs or any list of records the person wants summed, compared, ranked or charted.",
    body: `The records stay as they are on their own sheet; the summary is formulas
over them, so new rows update it.

## Sheets

1. **Summary**: one small table per question ("revenue by region", "orders by
   month"), each with a total row, then one chart for the comparison that
   matters most. The title of the chart says what to see.
2. **Data**: the records as a \`table\` with a header row and banding. Keep the
   person's columns and order; add calculated columns at the right
   (\`Amount = Units x Unit price\` as a formula).

## Formulas

- Totals by group: \`SUMIFS\`, \`COUNTIFS\`, \`AVERAGEIFS\` over absolute ranges of
  the data sheet: \`=SUMIFS(Orders!$F$5:$F$28,Orders!$B$5:$B$28,A5)\`.
- Totals by month from dates: add a \`Month\` column to the data
  (\`=DATE(YEAR(A5),MONTH(A5),1)\`), then \`SUMIFS\` on it.
- Shares: divide by the total cell, guarded: \`=IF($C$9=0,0,C5/$C$9)\`.
- Top items: sort the summary rows by value yourself when you write them,
  or rank with \`LARGE\` and look up the label with \`INDEX\`/\`MATCH\`.
- Never paste a number you worked out from the data: every summary figure is
  a formula, so it stays right when the data changes.

## Making it readable

- Freeze the header row of the data (\`freeze\`).
- Use a \`dataBar\` on the values of a summary table, a \`colorScale\` on a
  matrix (region x month), and a row rule (\`formula\`) for flags such as
  "over budget".
- Bar charts for categories with long names, column charts for months, a line
  for many points. One series per chart unless the comparison is the point.

## More than a few hundred rows

Write the rows to a CSV file first and set \`rowsFrom\` on the table, with
\`rows: []\`. Never paste thousands of rows into the spec.

## Before you deliver

Check that the summary total equals the total of the data (the counts and the
sum of the amount column), then preview.`,
    example: { tool: "create_workbook", filename: "orders-q1", spec: DATA_ANALYSIS },
  },
  {
    name: "tracker",
    skill: "office-excel",
    title: "A tracker or register",
    when: "A task list, project plan, issue log, risk register, inventory, contact list or any list people will keep updating.",
    body: `A tracker is used every day by people who did not build it. It must be hard
to break and show what needs attention without filtering.

- One \`table\` with the columns the person named, in their order. Add only the
  columns the job needs: owner, due date and status for tasks; impact,
  likelihood and owner for risks.
- Every column with a fixed set of answers gets a \`list\` validation (status,
  priority, yes/no) with a short \`error\` text. This keeps counts right.
- Dates are dates (\`YYYY-MM-DD\` strings with a date format), never text like
  "next week".
- A flag column computes what needs attention:
  \`=IF(AND(D5<>"Done",C5<TODAY()),"Late","")\`. Colour the whole row with a
  \`formula\` rule (\`=$E5="Late"\`) and grey out finished rows.
- Counts per status beside the table (\`COUNTIFS\`), so the state shows at a
  glance. A dashboard on its own sheet only when the person asks.
- Freeze the header row. Leave out totals unless a column is money or hours.
- Rows the person did not give stay out: a tracker starts with their items,
  or with one placeholder row (\`[[Task 1]]\`) when they gave none.`,
    example: { tool: "create_workbook", filename: "office-move-tracker", spec: TRACKER },
  },
  {
    name: "editing-workbooks",
    skill: "office-excel",
    title: "Changing a workbook the person gave you",
    when: "The person attached an .xlsx and asks to update figures, add rows, sheets or months, fix formulas or change a chart.",
    body: `Their workbook holds formulas, formats and links you cannot see in a quick
look. Change only what they asked for, with \`edit_workbook\`; never rebuild it
with \`create_workbook\`.

## Steps

1. \`read_text\` the file. Note the sheet names, the header row of each block,
   the row labels and where totals sit.
2. Write one plan with every change. Anchor cells by \`column\` header and \`row\`
   label as the file spells them; use A1 refs only where no label exists.
3. Run it with \`dryRun: true\` when the file is large or the anchors are
   unsure; the result shows what each op would touch.
4. Run it for real, then \`read_text\` the new copy and check the changed
   figures and every total that depends on them.
5. Tell the person in a sentence or two what changed and which totals moved.

## Common jobs

- **Update figures**: \`set_cell\` with \`column\` and \`row\`. A cell that holds a
  formula is a formula for a reason: change its inputs, not the formula,
  unless the formula is wrong.
- **Add a line to a block**: \`insert_rows\` \`before\` the total row's label, so
  the new row falls inside the \`SUM\` range and the total picks it up. Check
  the total afterwards.
- **Add a month or a period**: add the column's cells with \`set_cell\` and
  extend the totals that should include it.
- **New sheet**: \`add_sheet\` with a sheet from the workbook spec; its formulas
  may refer to the existing sheets by name.
- **Rename a sheet**: \`rename_sheet\`; formulas and charts that refer to it are
  rewritten.
- **Chart over other data**: \`update_chart\` with the new series by column
  header.

## Rules

- Keep their formats, colours and layout. Do not add titles, notes or
  formatting they did not ask for.
- If a change cannot be made with the edit ops, make the changes that can be
  made and say plainly which one is left and why.
- Findings about parts of their file you did not touch are information for
  the person, not errors for you to fix.`,
    edit: {
      on: "financial-model",
      tool: "edit_workbook",
      note: "Changing assumptions in a model: a new price and churn rate on the Inputs sheet.",
      plan: {
        ops: [
          { op: "set_cell", sheet: "Inputs", ref: "B8", value: 59 },
          { op: "set_cell", sheet: "Inputs", ref: "B7", value: 0.015 },
        ],
      },
    },
  },
];

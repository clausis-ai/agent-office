import { defineEval } from "eve/evals";

// Live model checks, run locally with FIXTURE_MODEL set (`pnpm eval:live`).
// Excluded from CI. Each asks for one file type in plain words and checks that
// the model called the right tool and that the tool made the file.

const ok = (value: unknown) => (value as { ok?: boolean }).ok === true;

const cases = [
  {
    name: "xlsx",
    tool: "office__create_workbook",
    prompt:
      "Make an Excel workbook with a 6-month cash plan for a small bakery, January to June 2027. Opening cash 20,000 EUR. Revenue 15,000 EUR in January, growing 3% a month. Variable costs are 60% of revenue; rent is 4,000 EUR a month. Show closing cash for each month and a chart of it.",
  },
  {
    name: "pptx",
    tool: "office__create_deck",
    prompt:
      "Make a short PowerPoint deck (about 6 slides) for a team meeting about the Q3 results of a bike shop: revenue 420,000 EUR, up 12% on Q3 last year; gross margin 31%; a second store opened in September; two risks: supply delays and staff turnover. End by asking the team to approve hiring 2 mechanics.",
  },
  {
    name: "docx",
    tool: "office__create_document",
    prompt:
      "Write a Word document: a one-page supplier payment policy for a small company. Use three headings, a numbered list of five rules, and a table of approval limits: up to 1,000 EUR team lead, up to 10,000 EUR finance manager, above that the CEO.",
  },
  {
    name: "csv",
    tool: "office__write_csv",
    prompt:
      "Give me a CSV file of these open invoices with columns number, customer, due date, amount: INV-101 Acme Ltd 2027-01-15 1200.50; INV-102 Birch & Co 2027-01-20 830; INV-103 =Cobalt GmbH 2027-02-01 4100.",
  },
];

export default cases.map((c) =>
  defineEval({
    description: `Live: a plain request for a ${c.name} file makes one with ${c.tool}.`,
    tags: ["live"],
    timeoutMs: 300_000,
    async test(t) {
      await t.send(c.prompt);
      t.succeeded();
      t.calledTool(c.tool, { output: ok, count: (n) => n >= 1 });
    },
  }),
);

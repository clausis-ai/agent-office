// Playbooks for documents: a report or proposal, a letter or memo, a contract
// and its redline, and edits to a document the person gave you.

import type { DocumentSpecInput } from "@vatsonai/office-spec";

import type { Playbook } from "./types";

const PROPOSAL: DocumentSpecInput = {
  lang: "en-US",
  title: "Proposal: a shared help desk for the three offices",
  subtitle: "Operations team · [[Date]]",
  footer: "Shared help desk proposal",
  pageNumbers: "pageOfTotal",
  blocks: [
    { kind: "heading", level: 1, text: "Summary" },
    {
      kind: "paragraph",
      text: [
        "We propose one help desk for the three offices, run by the four people who answer requests today. It costs ",
        { text: "$18,400 in the first year", bold: true },
        " and replaces three inboxes with one queue.",
      ],
    },
    { kind: "heading", level: 1, text: "The problem" },
    {
      kind: "paragraph",
      text: [
        "Each office answers its own requests by email. ",
        { text: "The same question is answered three times, and nobody sees the requests that wait longest.", footnote: "Request counts from the three inboxes, January to June." },
      ],
    },
    { kind: "heading", level: 1, text: "What we propose" },
    {
      kind: "list",
      style: "number",
      items: [
        { text: "One request form and one queue for all offices" },
        { text: "Saved answers for the 20 most common questions" },
        { text: "A weekly report of open and late requests" },
      ],
    },
    { kind: "heading", level: 1, text: "Cost" },
    {
      kind: "table",
      columns: ["Item", "First year (USD)"],
      rows: [
        ["Help desk software, 4 seats", 7200],
        ["Set-up and training", 4800],
        ["Moving saved answers and forms", 6400],
      ],
      total: true,
      currency: "USD",
      caption: "Prices from the supplier's quote; ongoing cost from year two is the software only.",
    },
    { kind: "heading", level: 1, text: "Plan" },
    {
      kind: "table",
      columns: ["Step", "When", "Owner"],
      rows: [
        ["Choose and buy the software", "[[Month 1]]", "[[Owner]]"],
        ["Move forms and saved answers", "[[Month 2]]", "[[Owner]]"],
        ["Switch off the office inboxes", "[[Month 3]]", "[[Owner]]"],
      ],
    },
    { kind: "heading", level: 1, text: "Decision needed" },
    { kind: "paragraph", text: "Approve the first-year budget of $18,400 so the set-up can start next month." },
  ],
};

const CONTRACT: DocumentSpecInput = {
  lang: "en-US",
  title: "Services agreement",
  subtitle: "Between [[Client name]] and [[Supplier name]] · [[Date]]",
  pageNumbers: "pageOfTotal",
  blocks: [
    { kind: "heading", level: 1, text: "Definitions" },
    {
      kind: "definitions",
      items: [
        { term: "Services", text: "the bookkeeping services described in clause 2." },
        { term: "Fee", text: "the monthly amount in clause 3.1." },
        { term: "Month", text: "a calendar month." },
      ],
    },
    { kind: "heading", level: 1, text: "Terms" },
    {
      kind: "list",
      style: "clauses",
      items: [
        { text: [{ text: "Term.", bold: true }, " This agreement starts on [[Start date]] and runs until either party ends it under clause 5."] },
        { text: [{ text: "Services.", bold: true }, " The Supplier provides the Services each Month."] },
        { text: "The Supplier closes the books of each Month by the 10th day of the next Month.", level: 1 },
        { text: "The Client gives the Supplier read access to its bank accounts.", level: 1 },
        { text: [{ text: "Fees.", bold: true }, " The Client pays for the Services as follows."] },
        { text: "The Fee is [[Monthly fee, USD]] per Month.", level: 1 },
        { text: "The Supplier invoices at the start of each Month; the Client pays within 30 days.", level: 1 },
        { text: [{ text: "Confidentiality.", bold: true }, " Each party keeps the other's information confidential during this agreement and for two years after it ends."] },
        { text: [{ text: "Ending the agreement.", bold: true }, " Either party may end this agreement with 60 days' written notice."] },
      ],
    },
  ],
};

export const WORD_PLAYBOOKS: Playbook[] = [
  {
    name: "report",
    skill: "office-word",
    title: "A report or proposal",
    when: "A report, proposal, business case, plan, white paper, study or any document of more than a page that someone reads to decide or understand.",
    body: `Busy readers read the title, the first section and the headings. Put the
answer there.

## Structure

1. \`title\` that states the subject, and a \`subtitle\` with who and when
   (\`[[Date]]\` when not given).
2. A \`toc\` block when the document runs past about five pages.
3. **Summary** first: the conclusion or the ask in two to four sentences,
   with the key figure in bold. Never "This document describes...".
4. The body: one level-1 heading per question the reader has (the problem,
   the options, the proposal, the cost, the plan, the risks). Level-2
   headings only when a section has parts.
5. **Decision needed** or **Next steps** last, when the document asks for
   something.

## Content blocks

- Figures with columns go in a \`table\` with \`total: true\` and \`currency\` for
  money, and a \`caption\` with the source or assumption.
- Steps in order are a \`number\` list; options or points are \`bullet\` lists.
  Never type "1." or "-" in a paragraph.
- A source goes in a \`footnote\` on the sentence it backs.
- A chart or diagram goes in as an \`image\` with \`alt\` and a \`caption\`.
- A wide table goes in a landscape \`section\`, followed by a \`section\` back to
  portrait.

## Writing

- Short paragraphs of 2-4 sentences. One idea per paragraph, the point first.
- Plain words and active verbs: "We propose", not "It is proposed".
- Every claim is the person's: no figures, causes or benefits they did not
  give. A section they gave nothing for gets a placeholder line, or is left
  out.
- Headings are short noun phrases or statements in sentence case.

## Before you deliver

Preview the document. Check the page count is right for the job, that no
heading sits alone at the bottom of a page, and that tables fit the page.`,
    example: { tool: "create_document", filename: "help-desk-proposal", spec: PROPOSAL },
  },
  {
    name: "letter-memo",
    skill: "office-word",
    title: "A letter or memo",
    when: "A business letter, a cover letter, a notice to a customer or employee, an internal memo or a short announcement.",
    body: `A letter or memo fits on one page and says why it was written in the first
two lines.

## Letter

- \`title\`: the subject line ("Change to your delivery days"); the sender's
  name and address in the \`header\` when the person gave them.
- First paragraph: the reason for writing. Then the details, then what the
  reader must do and by when.
- The recipient, date and greeting follow the conventions of the locale; use
  placeholders for the recipient's name and address when they are missing
  (\`[[Recipient name]]\`).
- End with the closing and the sender's name and role as the person gave
  them. Never invent a signatory.

## Memo

- \`title\`: "Memo: <subject>". The To, From, Date and Subject lines as a
  two-column table.
- The decision or news in the first sentence, then the reasons and the
  actions as a short list with owners and dates.

## Both

- One page. If the preview shows a second page, cut words, not margins.
- No headings in a letter; at most two or three in a memo.
- Formal or friendly as the person's request and audience suggest; keep the
  same tone throughout.`,
  },
  {
    name: "contract-redline",
    skill: "office-word",
    title: "A contract draft or a redline",
    when: "An agreement, terms, a policy with numbered rules, or a request to review, mark up or redline a contract.",
    body: `Contracts are read by lawyers clause by clause. Numbering must be real and
every change visible.

## A new draft

- \`definitions\` block for the defined terms, then the terms as a \`clauses\`
  list: 1, 1.1, 1.1.1. Each top-level clause opens with its name in bold
  ("Fees.").
- Refer to clauses by number in the text ("under clause 5").
- Parties, dates, amounts and notice periods the person did not give are
  placeholders: \`[[Monthly fee, USD]]\`. Never fill in a legal rule, a
  statutory period or a citation from memory.
- Use the same defined term every time; capitalise it as defined.

## A redline of their contract

1. \`read_text\` the file. Note the clause numbers and the exact wording you
   will anchor on.
2. One \`edit_document\` plan with \`track\` set (author: the reviewer's name, as
   the person gave it, or "Reviewer"):
   - change words with \`replace_text\` scoped to the words that change, so
     only those show as deleted and inserted;
   - add a clause with \`insert_blocks\` after the clause it follows;
   - remove a clause with \`delete_paragraph\`.
3. Preview the new copy and \`read_text\` it: the changes show as tracked.
4. In your reply, list each change with its clause and the reason in one
   line, so the person can explain it to the other side.

## Rules

- Never change wording the person did not ask about, even to fix style.
- Keep their numbering and defined terms; a new clause uses the same terms.
- If asked for an opinion on a clause, give it in your reply, not in the
  document, unless they ask for comments in the file.`,
    example: { tool: "create_document", filename: "services-agreement", spec: CONTRACT },
    edit: {
      tool: "edit_document",
      note: "A redline of that agreement: a longer notice period and a new clause, as tracked changes.",
      plan: {
        track: { author: "Reviewer" },
        ops: [
          { op: "replace_text", find: "60 days' written notice", replace: "90 days' written notice" },
          { op: "replace_text", find: "within 30 days", replace: "within 14 days" },
          {
            op: "insert_blocks",
            anchor: { text: "keeps the other's information confidential" },
            blocks: [{ kind: "list", style: "clauses", items: [{ text: [{ text: "Data protection.", bold: true }, " The Supplier handles personal data only on the Client's written instructions."] }] }],
          },
        ],
      },
    },
  },
  {
    name: "editing-documents",
    skill: "office-word",
    title: "Changing a document the person gave you",
    when: "The person attached a .docx and asks to update text, fill in a template, add or remove sections, or rewrite parts of it.",
    body: `Their document has its own styles, numbering, headers and fields. Change it
with \`edit_document\`; never rebuild it with \`create_document\`.

## Steps

1. \`read_text\` the file. Note the headings and the exact wording of the
   paragraphs you will change.
2. One plan with every change:
   - \`fill_placeholders\` for a template with \`{{Name}}\` or \`[[Name]]\` fields;
   - \`replace_text\` for words and figures (scope it with \`within\` a heading
     when the text appears more than once);
   - \`replace_paragraph\` to rewrite one paragraph; it keeps the paragraph's
     style;
   - \`insert_blocks\` after a heading or paragraph, or at a section's end with
     \`position: "section_end"\`; the new blocks take the document's styles;
   - \`delete_section\` and \`delete_paragraph\` to remove parts.
3. Set \`track\` when the person will review the changes or the document is a
   contract, policy or anything signed.
4. Preview the copy, \`read_text\` it to check the changed parts, and tell the
   person in a sentence what changed.

## Rules

- Anchor on text you read in this conversation, spelled as the file spells
  it. A failed op lists the closest matches; fix the anchor from that list.
- Keep their tone, terms and spelling (British or American) in new text.
- Do not touch headers, footers, styles or parts they did not mention.
- If a change is not possible with the edit ops, make the others and say
  which one is left and why.`,
    edit: {
      on: "report",
      tool: "edit_document",
      note: "Updating the proposal: a new figure, a rewritten summary and a new section.",
      plan: {
        ops: [
          { op: "replace_text", find: "$18,400", replace: "$17,900" },
          { op: "replace_text", find: "Moving saved answers and forms", replace: "Moving forms and saved answers" },
          {
            op: "insert_blocks",
            anchor: { heading: "Plan" },
            position: "section_end",
            blocks: [
              { kind: "heading", level: 1, text: "Risks" },
              { kind: "list", style: "bullet", items: [{ text: "Staff keep answering by email: the office inboxes reply with a link to the form." }] },
            ],
          },
        ],
      },
    },
  },
];

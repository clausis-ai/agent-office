// Playbooks for decks: a pitch, a business review and edits to a deck the
// person gave you.

import type { DeckSpecInput } from "@vatsonai/office-spec";

import type { Playbook } from "./types";

const PITCH: DeckSpecInput = {
  lang: "en-US",
  title: "Brightline seed round",
  footer: "Brightline · Seed round",
  theme: { colors: { accent: "0F766E" } },
  slides: [
    { kind: "title", title: "Brightline: bookkeeping that closes itself", subtitle: "Seed round, [[Meeting date]]" },
    {
      kind: "cards",
      title: "Small firms lose two days a month to closing the books",
      layout: "row",
      cards: [
        { title: "Manual matching", body: "Bank lines are matched to invoices by hand", tone: "negative" },
        { title: "Late numbers", body: "Owners see last month's results after the 20th", tone: "negative" },
        { title: "Costly fixes", body: "Errors are found by the accountant at year end", tone: "negative" },
      ],
    },
    {
      kind: "imageText",
      title: "Brightline matches every bank line as it arrives",
      image: {
        src: "data:image/svg+xml;base64,PHN2ZyB4bWxucz0iaHR0cDovL3d3dy53My5vcmcvMjAwMC9zdmciIHZpZXdCb3g9IjAgMCA0MDAgMzAwIj48cmVjdCB3aWR0aD0iNDAwIiBoZWlnaHQ9IjMwMCIgcng9IjE2IiBmaWxsPSIjRjBGREZBIi8+PHJlY3QgeD0iMzAiIHk9IjQwIiB3aWR0aD0iMTUwIiBoZWlnaHQ9IjMwIiByeD0iNiIgZmlsbD0iIzBGNzY2RSIvPjxyZWN0IHg9IjIyMCIgeT0iNDAiIHdpZHRoPSIxNTAiIGhlaWdodD0iMzAiIHJ4PSI2IiBmaWxsPSIjOTlGNkU0Ii8+PHJlY3QgeD0iMzAiIHk9IjExMCIgd2lkdGg9IjE1MCIgaGVpZ2h0PSIzMCIgcng9IjYiIGZpbGw9IiMwRjc2NkUiLz48cmVjdCB4PSIyMjAiIHk9IjExMCIgd2lkdGg9IjE1MCIgaGVpZ2h0PSIzMCIgcng9IjYiIGZpbGw9IiM5OUY2RTQiLz48cmVjdCB4PSIzMCIgeT0iMTgwIiB3aWR0aD0iMTUwIiBoZWlnaHQ9IjMwIiByeD0iNiIgZmlsbD0iIzBGNzY2RSIvPjxyZWN0IHg9IjIyMCIgeT0iMTgwIiB3aWR0aD0iMTUwIiBoZWlnaHQ9IjMwIiByeD0iNiIgZmlsbD0iIzk5RjZFNCIvPjwvc3ZnPg==",
        alt: "Bank lines on the left matched to invoices on the right",
      },
      bullets: ["Reads the bank feed every hour", "Matches lines to invoices and receipts", "Asks the owner only about the lines it cannot match"],
    },
    {
      kind: "chart",
      title: "Paying firms grew from 40 to 310 in six months",
      chart: {
        type: "column",
        categories: ["Month 1", "Month 2", "Month 3", "Month 4", "Month 5", "Month 6"],
        series: [{ name: "Paying firms", values: [40, 72, 115, 170, 236, 310] }],
        numFmt: "#,##0",
      },
      stats: [
        { value: "310", caption: "paying firms after six months" },
        { value: "3%", caption: "monthly churn" },
      ],
    },
    {
      kind: "comparison",
      title: "The only option that closes the month without an accountant",
      options: ["Brightline", "Spreadsheet", "Outsourced"],
      highlight: 0,
      rows: [
        { criterion: "Matches bank lines", values: [true, false, true] },
        { criterion: "Results by the 3rd", values: [true, false, false] },
        { criterion: "Price per month", values: ["$49", "$0", "$400+"] },
      ],
    },
    {
      kind: "timeline",
      title: "The round takes us to 2,000 firms in 18 months",
      steps: [
        { label: "Months 1-6", title: "Payroll matching" },
        { label: "Months 7-12", title: "Accountant portal" },
        { label: "Months 13-18", title: "2,000 paying firms" },
      ],
    },
    {
      kind: "decision",
      title: "We are raising $1.5M to reach 2,000 firms",
      ask: "Join the seed round of $1.5M",
      fields: [
        { label: "Use of funds", value: "Product 60%, sales 30%, operations 10%" },
        { label: "Runway", value: "18 months" },
        { label: "Close", value: "[[Target close date]]" },
      ],
    },
    { kind: "closing", title: "Questions and next steps", contact: "[[Founder name, email]]" },
  ],
};

const REVIEW: DeckSpecInput = {
  lang: "en-US",
  title: "Q3 review, customer support",
  footer: "Customer support · Q3 review",
  theme: { colors: { accent: "1D4ED8" } },
  slides: [
    { kind: "title", title: "Q3 review: customer support", subtitle: "[[Meeting date]]" },
    {
      kind: "cards",
      title: "Summary",
      layout: "list",
      cards: [
        { title: "Tickets rose 18% while the team stayed at 12 people" },
        { title: "First reply time held under 4 hours" },
        { title: "Satisfaction fell from 92% to 88%" },
      ],
    },
    {
      kind: "kpis",
      title: "Replies stayed fast as volume grew",
      items: [
        { value: "8,260", label: "tickets", delta: "+18%", trend: "up", good: "down" },
        { value: "3.6 h", label: "first reply", delta: "-0.2 h", trend: "down", good: "down" },
        { value: "88%", label: "satisfied", delta: "-4 pt", trend: "down" },
      ],
    },
    {
      kind: "chart",
      title: "Volume grew every month of the quarter",
      chart: {
        type: "column",
        categories: ["July", "August", "September"],
        series: [{ name: "Tickets", values: [2540, 2750, 2970] }],
        numFmt: "#,##0",
      },
      takeaway: "September was the busiest month on record.",
    },
    {
      kind: "twoColumn",
      title: "What worked and what did not",
      left: { heading: "Worked", tone: "positive", bullets: ["Saved replies for the top 20 questions", "Weekend rota"] },
      right: { heading: "Did not work", tone: "negative", bullets: ["Billing questions waited for finance", "Chat backlog on Mondays"] },
    },
    {
      kind: "cards",
      title: "Next steps",
      layout: "list",
      cards: [
        { title: "Route billing questions to finance directly", fields: [{ label: "Owner", value: "[[Owner]]" }, { label: "Due", value: "[[Due date]]" }] },
        { title: "Add one chat agent on Mondays", fields: [{ label: "Owner", value: "[[Owner]]" }, { label: "Due", value: "[[Due date]]" }] },
      ],
    },
    { kind: "closing", title: "Decision: approve one more chat agent for Mondays" },
  ],
};

export const POWERPOINT_PLAYBOOKS: Playbook[] = [
  {
    name: "pitch-deck",
    skill: "office-powerpoint",
    title: "A pitch or proposal deck",
    when: "An investor pitch, a sales pitch, a proposal to management or any deck that asks the audience for money, a yes or a next step.",
    body: `A pitch is an argument. Each slide earns the next one, and the last asks for
something specific.

## The order

| Slide | Kind | Says |
|---|---|---|
| Title | \`title\` | The company or project and what it does, in one line |
| Problem | \`cards\` (2-3, tone negative) or \`stat\` | Who has the problem and what it costs them |
| Solution | \`imageText\` or \`cards\` | What it does, in the customer's words |
| Proof | \`chart\` with \`stats\`, or \`kpis\` | Traction, results, pilots: the person's figures only |
| Market or model | \`stat\` or \`table\` | Size of the market, price, how money comes in |
| Alternatives | \`comparison\` with \`highlight\` | Why this option wins, on 3-5 criteria |
| Plan | \`timeline\` | What happens next, with dates or phases |
| Team | \`cards\` (\`numbered: false\` when available) | Only people the person named |
| Ask | \`decision\` | The amount or the yes, what it buys, by when |
| Close | \`closing\` | Contact or next step |

Leave out any slide the person gave no material for, rather than filling it:
a pitch without traction has no proof slide. Use placeholders only for facts
every pitch needs (the meeting date, the amount asked).

## Writing the slides

- The title of each slide is its claim: "Paying firms grew from 40 to 310 in
  six months", not "Traction". Read the titles alone in order: they must tell
  the story.
- One idea per slide, 2-4 items on it. A lone figure joins the slide it
  supports as a \`stats\` card.
- Numbers on slides are rounded the way people say them ($1.5M, 310 firms);
  exact figures go in the notes.
- Put what the speaker will say in \`notes\`: the detail, the source, the
  answer to the obvious question.
- Pick an accent colour from the person's brand or the topic, and keep the
  default light background.

## Before you deliver

Preview the deck. Fix every text that does not fit by cutting words or
splitting the slide, never by hoping it shrinks. Check every figure against
the request.`,
    example: { tool: "create_deck", filename: "seed-round", spec: PITCH },
  },
  {
    name: "business-review",
    skill: "office-powerpoint",
    title: "A results or business review",
    when: "A monthly, quarterly or yearly review, a board update, a project status report or any deck that reports results to a meeting.",
    body: `A review answers three questions in order: how did we do, why, and what do
we do now. The audience should know the answer after the second slide.

## The order

1. \`title\` with the period and the meeting date.
2. **Summary**: \`cards\` with \`layout: "list"\`, 3-5 messages, each a full
   sentence with its figure. This is the slide people remember.
3. **Results**: \`kpis\` for 3-4 headline measures with their change and
   direction (\`good: "down"\` for costs, churn, reply times), then one \`chart\`
   per trend that matters, with a \`takeaway\`.
4. **Plan vs actual**: a small \`table\` with \`total: true\` and \`currency\`, or a
   \`waterfall\` chart for a bridge from plan to actual.
5. **What worked and what did not**: \`twoColumn\` with \`tone\` positive and
   negative.
6. **Risks**: \`cards\`, one per risk, fields Impact, Likelihood, Mitigation.
7. **Next steps**: \`cards\` with \`layout: "list"\`, fields Owner and Due.
8. \`closing\` that names the decision the meeting must take.

Use \`section\` slides only in decks of more than ten slides.

## Rules for results

- Report only the person's figures and the differences you work out from
  them; check each sum step by step.
- State the figure, not a judgement: "Satisfaction fell from 92% to 88%", not
  "a worrying drop". Give a cause only when the person gave it.
- A rate next to an amount goes on a second axis (\`secondaryAxis\`) of the same
  chart, or on its own chart.
- More than six rows of figures belong in a workbook; put the summary on the
  slide and say where the detail is.`,
    example: { tool: "create_deck", filename: "q3-support-review", spec: REVIEW },
  },
  {
    name: "editing-decks",
    skill: "office-powerpoint",
    title: "Changing a deck the person gave you",
    when: "The person attached a .pptx and asks to update figures or text, add, remove or reorder slides, or refresh a chart.",
    body: `Their deck has its own masters, layouts and colours. Change it with
\`edit_deck\`; never rebuild it with \`create_deck\`.

## Steps

1. \`read_text\` the deck, or run the plan with \`dryRun: true\`, to see each
   slide's title, shapes and charts as the file names them.
2. Anchor each op on a slide by its title text (or number) and on a shape by
   \`placeholder\`, its \`name\` from the outline, or text it contains.
3. Put every change in one plan: \`set_text\`, \`replace_text\`, \`update_chart\`,
   \`add_slide\`, \`delete_slide\`, \`move_slide\`.
4. Preview the new copy and check the slides you changed, then say in a
   sentence what changed.

## Common jobs

- **New figures in a chart**: \`update_chart\` with the new categories and
  series values; the chart keeps its colours and axes.
- **A wording change everywhere** (a product name, a date): \`replace_text\`
  without \`slide\`, with \`notes: true\` when the notes must change too.
- **A new slide**: \`add_slide\` with a slide from the deck spec. It takes the
  layout that matches its kind, or the one you name with \`layout\` from the
  outline. Check it in the preview; if it does not match the deck, say so.
- **Reorder**: \`move_slide\` by title.

## Rules

- Keep their wording style, capitalisation and colours.
- Do not restyle slides you were not asked to change.
- If a change is not possible with the edit ops (a new shape, a picture swap),
  make the rest and tell the person which part is left.`,
    edit: {
      on: "business-review",
      tool: "edit_deck",
      note: "Updating a review deck: corrected September figure, a new title and one slide moved.",
      plan: {
        ops: [
          { op: "update_chart", slide: "Volume grew every month of the quarter", categories: ["July", "August", "September"], series: [{ name: "Tickets", values: [2540, 2750, 3010] }] },
          { op: "set_text", slide: "Volume grew every month of the quarter", shape: { placeholder: "title" }, text: "Volume grew every month, to 3,010 in September" },
          { op: "move_slide", slide: "What worked and what did not", to: 3 },
        ],
      },
    },
  },
];

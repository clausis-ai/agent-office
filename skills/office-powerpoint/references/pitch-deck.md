# A pitch or proposal deck

Use this when: An investor pitch, a sales pitch, a proposal to management or any deck that asks the audience for money, a yes or a next step.

A pitch is an argument. Each slide earns the next one, and the last asks for
something specific.

## The order

| Slide | Kind | Says |
|---|---|---|
| Title | `title` | The company or project and what it does, in one line |
| Problem | `cards` (2-3, tone negative) or `stat` | Who has the problem and what it costs them |
| Solution | `imageText` or `cards` | What it does, in the customer's words |
| Proof | `chart` with `stats`, or `kpis` | Traction, results, pilots: the person's figures only |
| Market or model | `stat` or `table` | Size of the market, price, how money comes in |
| Alternatives | `comparison` with `highlight` | Why this option wins, on 3-5 criteria |
| Plan | `timeline` | What happens next, with dates or phases |
| Team | `cards` (`numbered: false` when available) | Only people the person named |
| Ask | `decision` | The amount or the yes, what it buys, by when |
| Close | `closing` | Contact or next step |

Leave out any slide the person gave no material for, rather than filling it:
a pitch without traction has no proof slide. Use placeholders only for facts
every pitch needs (the meeting date, the amount asked).

## Writing the slides

- The title of each slide is its claim: "Paying firms grew from 40 to 310 in
  six months", not "Traction". Read the titles alone in order: they must tell
  the story.
- One idea per slide, 2-4 items on it. A lone figure joins the slide it
  supports as a `stats` card.
- Numbers on slides are rounded the way people say them ($1.5M, 310 firms);
  exact figures go in the notes.
- Put what the speaker will say in `notes`: the detail, the source, the
  answer to the obvious question.
- Pick an accent colour from the person's brand or the topic, and keep the
  default light background.

## Before you deliver

Preview the deck. Fix every text that does not fit by cutting words or
splitting the slide, never by hoping it shrinks. Check every figure against
the request.

## Example

A complete `create_deck` call that builds with no findings. Use its structure, not its content: every figure, name and date in your file comes from the person.

```json
{
  "filename": "seed-round",
  "spec": {
    "lang": "en-US",
    "title": "Brightline seed round",
    "footer": "Brightline · Seed round",
    "theme": {"colors":{"accent":"0F766E"}},
    "slides": [
      {
        "kind": "title",
        "title": "Brightline: bookkeeping that closes itself",
        "subtitle": "Seed round, [[Meeting date]]"
      },
      {
        "kind": "cards",
        "title": "Small firms lose two days a month to closing the books",
        "layout": "row",
        "cards": [
          {
            "title": "Manual matching",
            "body": "Bank lines are matched to invoices by hand",
            "tone": "negative"
          },
          {
            "title": "Late numbers",
            "body": "Owners see last month's results after the 20th",
            "tone": "negative"
          },
          {
            "title": "Costly fixes",
            "body": "Errors are found by the accountant at year end",
            "tone": "negative"
          }
        ]
      },
      {
        "kind": "imageText",
        "title": "Brightline matches every bank line as it arrives",
        "image": {
          "src": "data:image/svg+xml;base64,PHN2ZyB4bWxucz0iaHR0cDovL3d3dy53My5vcmcvMjAwMC9zdmciIHZpZXdCb3g9IjAgMCA0MDAgMzAwIj48cmVjdCB3aWR0aD0iNDAwIiBoZWlnaHQ9IjMwMCIgcng9IjE2IiBmaWxsPSIjRjBGREZBIi8+PHJlY3QgeD0iMzAiIHk9IjQwIiB3aWR0aD0iMTUwIiBoZWlnaHQ9IjMwIiByeD0iNiIgZmlsbD0iIzBGNzY2RSIvPjxyZWN0IHg9IjIyMCIgeT0iNDAiIHdpZHRoPSIxNTAiIGhlaWdodD0iMzAiIHJ4PSI2IiBmaWxsPSIjOTlGNkU0Ii8+PHJlY3QgeD0iMzAiIHk9IjExMCIgd2lkdGg9IjE1MCIgaGVpZ2h0PSIzMCIgcng9IjYiIGZpbGw9IiMwRjc2NkUiLz48cmVjdCB4PSIyMjAiIHk9IjExMCIgd2lkdGg9IjE1MCIgaGVpZ2h0PSIzMCIgcng9IjYiIGZpbGw9IiM5OUY2RTQiLz48cmVjdCB4PSIzMCIgeT0iMTgwIiB3aWR0aD0iMTUwIiBoZWlnaHQ9IjMwIiByeD0iNiIgZmlsbD0iIzBGNzY2RSIvPjxyZWN0IHg9IjIyMCIgeT0iMTgwIiB3aWR0aD0iMTUwIiBoZWlnaHQ9IjMwIiByeD0iNiIgZmlsbD0iIzk5RjZFNCIvPjwvc3ZnPg==",
          "alt": "Bank lines on the left matched to invoices on the right"
        },
        "bullets": [
          "Reads the bank feed every hour",
          "Matches lines to invoices and receipts",
          "Asks the owner only about the lines it cannot match"
        ]
      },
      {
        "kind": "chart",
        "title": "Paying firms grew from 40 to 310 in six months",
        "chart": {
          "type": "column",
          "categories": ["Month 1","Month 2","Month 3","Month 4","Month 5","Month 6"],
          "series": [{"name":"Paying firms","values":[40,72,115,170,236,310]}],
          "numFmt": "#,##0"
        },
        "stats": [
          {"value":"310","caption":"paying firms after six months"},
          {"value":"3%","caption":"monthly churn"}
        ]
      },
      {
        "kind": "comparison",
        "title": "The only option that closes the month without an accountant",
        "options": ["Brightline","Spreadsheet","Outsourced"],
        "highlight": 0,
        "rows": [
          {"criterion":"Matches bank lines","values":[true,false,true]},
          {"criterion":"Results by the 3rd","values":[true,false,false]},
          {"criterion":"Price per month","values":["$49","$0","$400+"]}
        ]
      },
      {
        "kind": "timeline",
        "title": "The round takes us to 2,000 firms in 18 months",
        "steps": [
          {"label":"Months 1-6","title":"Payroll matching"},
          {"label":"Months 7-12","title":"Accountant portal"},
          {"label":"Months 13-18","title":"2,000 paying firms"}
        ]
      },
      {
        "kind": "decision",
        "title": "We are raising $1.5M to reach 2,000 firms",
        "ask": "Join the seed round of $1.5M",
        "fields": [
          {"label":"Use of funds","value":"Product 60%, sales 30%, operations 10%"},
          {"label":"Runway","value":"18 months"},
          {"label":"Close","value":"[[Target close date]]"}
        ]
      },
      {"kind":"closing","title":"Questions and next steps","contact":"[[Founder name, email]]"}
    ]
  }
}
```

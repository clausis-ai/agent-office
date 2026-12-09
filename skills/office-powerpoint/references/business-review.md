# A results or business review

Use this when: A monthly, quarterly or yearly review, a board update, a project status report or any deck that reports results to a meeting.

A review answers three questions in order: how did we do, why, and what do
we do now. The audience should know the answer after the second slide.

## The order

1. `title` with the period and the meeting date.
2. **Summary**: `cards` with `layout: "list"`, 3-5 messages, each a full
   sentence with its figure. This is the slide people remember.
3. **Results**: `kpis` for 3-4 headline measures with their change and
   direction (`good: "down"` for costs, churn, reply times), then one `chart`
   per trend that matters, with a `takeaway`.
4. **Plan vs actual**: a small `table` with `total: true` and `currency`, or a
   `waterfall` chart for a bridge from plan to actual.
5. **What worked and what did not**: `twoColumn` with `tone` positive and
   negative.
6. **Risks**: `cards`, one per risk, fields Impact, Likelihood, Mitigation.
7. **Next steps**: `cards` with `layout: "list"`, fields Owner and Due.
8. `closing` that names the decision the meeting must take.

Use `section` slides only in decks of more than ten slides.

## Rules for results

- Report only the person's figures and the differences you work out from
  them; check each sum step by step.
- State the figure, not a judgement: "Satisfaction fell from 92% to 88%", not
  "a worrying drop". Give a cause only when the person gave it.
- A rate next to an amount goes on a second axis (`secondaryAxis`) of the same
  chart, or on its own chart.
- More than six rows of figures belong in a workbook; put the summary on the
  slide and say where the detail is.

## Example

A complete `create_deck` call that builds with no findings. Use its structure, not its content: every figure, name and date in your file comes from the person.

```json
{
  "filename": "q3-support-review",
  "spec": {
    "lang": "en-US",
    "title": "Q3 review, customer support",
    "footer": "Customer support · Q3 review",
    "theme": {"colors":{"accent":"1D4ED8"}},
    "slides": [
      {"kind":"title","title":"Q3 review: customer support","subtitle":"[[Meeting date]]"},
      {
        "kind": "cards",
        "title": "Summary",
        "layout": "list",
        "cards": [
          {"title":"Tickets rose 18% while the team stayed at 12 people"},
          {"title":"First reply time held under 4 hours"},
          {"title":"Satisfaction fell from 92% to 88%"}
        ]
      },
      {
        "kind": "kpis",
        "title": "Replies stayed fast as volume grew",
        "items": [
          {"value":"8,260","label":"tickets","delta":"+18%","trend":"up","good":"down"},
          {"value":"3.6 h","label":"first reply","delta":"-0.2 h","trend":"down","good":"down"},
          {"value":"88%","label":"satisfied","delta":"-4 pt","trend":"down"}
        ]
      },
      {
        "kind": "chart",
        "title": "Volume grew every month of the quarter",
        "chart": {
          "type": "column",
          "categories": ["July","August","September"],
          "series": [{"name":"Tickets","values":[2540,2750,2970]}],
          "numFmt": "#,##0"
        },
        "takeaway": "September was the busiest month on record."
      },
      {
        "kind": "twoColumn",
        "title": "What worked and what did not",
        "left": {
          "heading": "Worked",
          "tone": "positive",
          "bullets": ["Saved replies for the top 20 questions","Weekend rota"]
        },
        "right": {
          "heading": "Did not work",
          "tone": "negative",
          "bullets": ["Billing questions waited for finance","Chat backlog on Mondays"]
        }
      },
      {
        "kind": "cards",
        "title": "Next steps",
        "layout": "list",
        "cards": [
          {
            "title": "Route billing questions to finance directly",
            "fields": [{"label":"Owner","value":"[[Owner]]"},{"label":"Due","value":"[[Due date]]"}]
          },
          {
            "title": "Add one chat agent on Mondays",
            "fields": [{"label":"Owner","value":"[[Owner]]"},{"label":"Due","value":"[[Due date]]"}]
          }
        ]
      },
      {"kind":"closing","title":"Decision: approve one more chat agent for Mondays"}
    ]
  }
}
```

# A report or proposal

Use this when: A report, proposal, business case, plan, white paper, study or any document of more than a page that someone reads to decide or understand.

Busy readers read the title, the first section and the headings. Put the
answer there.

## Structure

1. `title` that states the subject, and a `subtitle` with who and when
   (`[[Date]]` when not given).
2. A `toc` block when the document runs past about five pages.
3. **Summary** first: the conclusion or the ask in two to four sentences,
   with the key figure in bold. Never "This document describes...".
4. The body: one level-1 heading per question the reader has (the problem,
   the options, the proposal, the cost, the plan, the risks). Level-2
   headings only when a section has parts.
5. **Decision needed** or **Next steps** last, when the document asks for
   something.

## Content blocks

- Figures with columns go in a `table` with `total: true` and `currency` for
  money, and a `caption` with the source or assumption.
- Steps in order are a `number` list; options or points are `bullet` lists.
  Never type "1." or "-" in a paragraph.
- A source goes in a `footnote` on the sentence it backs.
- A chart or diagram goes in as an `image` with `alt` and a `caption`.
- A wide table goes in a landscape `section`, followed by a `section` back to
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
heading sits alone at the bottom of a page, and that tables fit the page.

## Example

A complete `create_document` call that builds with no findings. Use its structure, not its content: every figure, name and date in your file comes from the person.

```json
{
  "filename": "help-desk-proposal",
  "spec": {
    "lang": "en-US",
    "title": "Proposal: a shared help desk for the three offices",
    "subtitle": "Operations team · [[Date]]",
    "footer": "Shared help desk proposal",
    "pageNumbers": "pageOfTotal",
    "blocks": [
      {"kind":"heading","level":1,"text":"Summary"},
      {
        "kind": "paragraph",
        "text": [
          "We propose one help desk for the three offices, run by the four people who answer requests today. It costs ",
          {"text":"$18,400 in the first year","bold":true},
          " and replaces three inboxes with one queue."
        ]
      },
      {"kind":"heading","level":1,"text":"The problem"},
      {
        "kind": "paragraph",
        "text": [
          "Each office answers its own requests by email. ",
          {
            "text": "The same question is answered three times, and nobody sees the requests that wait longest.",
            "footnote": "Request counts from the three inboxes, January to June."
          }
        ]
      },
      {"kind":"heading","level":1,"text":"What we propose"},
      {
        "kind": "list",
        "style": "number",
        "items": [
          {"text":"One request form and one queue for all offices"},
          {"text":"Saved answers for the 20 most common questions"},
          {"text":"A weekly report of open and late requests"}
        ]
      },
      {"kind":"heading","level":1,"text":"Cost"},
      {
        "kind": "table",
        "columns": ["Item","First year (USD)"],
        "rows": [
          ["Help desk software, 4 seats",7200],
          ["Set-up and training",4800],
          ["Moving saved answers and forms",6400]
        ],
        "total": true,
        "currency": "USD",
        "caption": "Prices from the supplier's quote; ongoing cost from year two is the software only."
      },
      {"kind":"heading","level":1,"text":"Plan"},
      {
        "kind": "table",
        "columns": ["Step","When","Owner"],
        "rows": [
          ["Choose and buy the software","[[Month 1]]","[[Owner]]"],
          ["Move forms and saved answers","[[Month 2]]","[[Owner]]"],
          ["Switch off the office inboxes","[[Month 3]]","[[Owner]]"]
        ]
      },
      {"kind":"heading","level":1,"text":"Decision needed"},
      {
        "kind": "paragraph",
        "text": "Approve the first-year budget of $18,400 so the set-up can start next month."
      }
    ]
  }
}
```

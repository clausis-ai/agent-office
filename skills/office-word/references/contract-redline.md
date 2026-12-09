# A contract draft or a redline

Use this when: An agreement, terms, a policy with numbered rules, or a request to review, mark up or redline a contract.

Contracts are read by lawyers clause by clause. Numbering must be real and
every change visible.

## A new draft

- `definitions` block for the defined terms, then the terms as a `clauses`
  list: 1, 1.1, 1.1.1. Each top-level clause opens with its name in bold
  ("Fees.").
- Refer to clauses by number in the text ("under clause 5").
- Parties, dates, amounts and notice periods the person did not give are
  placeholders: `[[Monthly fee, USD]]`. Never fill in a legal rule, a
  statutory period or a citation from memory.
- Use the same defined term every time; capitalise it as defined.

## A redline of their contract

1. `read_text` the file. Note the clause numbers and the exact wording you
   will anchor on.
2. One `edit_document` plan with `track` set (author: the reviewer's name, as
   the person gave it, or "Reviewer"):
   - change words with `replace_text` scoped to the words that change, so
     only those show as deleted and inserted;
   - add a clause with `insert_blocks` after the clause it follows;
   - remove a clause with `delete_paragraph`.
3. Preview the new copy and `read_text` it: the changes show as tracked.
4. In your reply, list each change with its clause and the reason in one
   line, so the person can explain it to the other side.

## Rules

- Never change wording the person did not ask about, even to fix style.
- Keep their numbering and defined terms; a new clause uses the same terms.
- If asked for an opinion on a clause, give it in your reply, not in the
  document, unless they ask for comments in the file.

## Example

A complete `create_document` call that builds with no findings. Use its structure, not its content: every figure, name and date in your file comes from the person.

```json
{
  "filename": "services-agreement",
  "spec": {
    "lang": "en-US",
    "title": "Services agreement",
    "subtitle": "Between [[Client name]] and [[Supplier name]] · [[Date]]",
    "pageNumbers": "pageOfTotal",
    "blocks": [
      {"kind":"heading","level":1,"text":"Definitions"},
      {
        "kind": "definitions",
        "items": [
          {"term":"Services","text":"the bookkeeping services described in clause 2."},
          {"term":"Fee","text":"the monthly amount in clause 3.1."},
          {"term":"Month","text":"a calendar month."}
        ]
      },
      {"kind":"heading","level":1,"text":"Terms"},
      {
        "kind": "list",
        "style": "clauses",
        "items": [
          {
            "text": [
              {"text":"Term.","bold":true},
              " This agreement starts on [[Start date]] and runs until either party ends it under clause 5."
            ]
          },
          {
            "text": [{"text":"Services.","bold":true}," The Supplier provides the Services each Month."]
          },
          {
            "text": "The Supplier closes the books of each Month by the 10th day of the next Month.",
            "level": 1
          },
          {"text":"The Client gives the Supplier read access to its bank accounts.","level":1},
          {"text":[{"text":"Fees.","bold":true}," The Client pays for the Services as follows."]},
          {"text":"The Fee is [[Monthly fee, USD]] per Month.","level":1},
          {
            "text": "The Supplier invoices at the start of each Month; the Client pays within 30 days.",
            "level": 1
          },
          {
            "text": [
              {"text":"Confidentiality.","bold":true},
              " Each party keeps the other's information confidential during this agreement and for two years after it ends."
            ]
          },
          {
            "text": [
              {"text":"Ending the agreement.","bold":true},
              " Either party may end this agreement with 60 days' written notice."
            ]
          }
        ]
      }
    ]
  }
}
```

## Example edit

A redline of that agreement: a longer notice period and a new clause, as tracked changes. The `edit_document` call:

```json
{
  "path": "services-agreement.docx",
  "plan": {
    "track": {"author":"Reviewer"},
    "ops": [
      {"op":"replace_text","find":"60 days' written notice","replace":"90 days' written notice"},
      {"op":"replace_text","find":"within 30 days","replace":"within 14 days"},
      {
        "op": "insert_blocks",
        "anchor": {"text":"keeps the other's information confidential"},
        "blocks": [
          {
            "kind": "list",
            "style": "clauses",
            "items": [
              {
                "text": [
                  {"text":"Data protection.","bold":true},
                  " The Supplier handles personal data only on the Client's written instructions."
                ]
              }
            ]
          }
        ]
      }
    ]
  }
}
```

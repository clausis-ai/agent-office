# Changing a document the person gave you

Use this when: The person attached a .docx and asks to update text, fill in a template, add or remove sections, or rewrite parts of it.

Their document has its own styles, numbering, headers and fields. Change it
with `edit_document`; never rebuild it with `create_document`.

## Steps

1. `read_text` the file. Note the headings and the exact wording of the
   paragraphs you will change.
2. One plan with every change:
   - `fill_placeholders` for a template with `{{Name}}` or `[[Name]]` fields;
   - `replace_text` for words and figures (scope it with `within` a heading
     when the text appears more than once);
   - `replace_paragraph` to rewrite one paragraph; it keeps the paragraph's
     style;
   - `insert_blocks` after a heading or paragraph, or at a section's end with
     `position: "section_end"`; the new blocks take the document's styles;
   - `delete_section` and `delete_paragraph` to remove parts.
3. Set `track` when the person will review the changes or the document is a
   contract, policy or anything signed.
4. Preview the copy, `read_text` it to check the changed parts, and tell the
   person in a sentence what changed.

## Rules

- Anchor on text you read in this conversation, spelled as the file spells
  it. A failed op lists the closest matches; fix the anchor from that list.
- Keep their tone, terms and spelling (British or American) in new text.
- Do not touch headers, footers, styles or parts they did not mention.
- If a change is not possible with the edit ops, make the others and say
  which one is left and why.

## Example edit

Updating the proposal: a new figure, a rewritten summary and a new section. The `edit_document` call:

```json
{
  "path": "help-desk-proposal.docx",
  "plan": {
    "ops": [
      {"op":"replace_text","find":"$18,400","replace":"$17,900"},
      {
        "op": "replace_text",
        "find": "Moving saved answers and forms",
        "replace": "Moving forms and saved answers"
      },
      {
        "op": "insert_blocks",
        "anchor": {"heading":"Plan"},
        "position": "section_end",
        "blocks": [
          {"kind":"heading","level":1,"text":"Risks"},
          {
            "kind": "list",
            "style": "bullet",
            "items": [
              {
                "text": "Staff keep answering by email: the office inboxes reply with a link to the form."
              }
            ]
          }
        ]
      }
    ]
  }
}
```

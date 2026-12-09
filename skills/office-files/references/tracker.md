# A tracker or register

Use this when: A task list, project plan, issue log, risk register, inventory, contact list or any list people will keep updating.

A tracker is used every day by people who did not build it. It must be hard
to break and show what needs attention without filtering.

- One `table` with the columns the person named, in their order. Add only the
  columns the job needs: owner, due date and status for tasks; impact,
  likelihood and owner for risks.
- Every column with a fixed set of answers gets a `list` validation (status,
  priority, yes/no) with a short `error` text. This keeps counts right.
- Dates are dates (`YYYY-MM-DD` strings with a date format), never text like
  "next week".
- A flag column computes what needs attention:
  `=IF(AND(D5<>"Done",C5<TODAY()),"Late","")`. Colour the whole row with a
  `formula` rule (`=$E5="Late"`) and grey out finished rows.
- Counts per status beside the table (`COUNTIFS`), so the state shows at a
  glance. A dashboard on its own sheet only when the person asks.
- Freeze the header row. Leave out totals unless a column is money or hours.
- Rows the person did not give stay out: a tracker starts with their items,
  or with one placeholder row (`[[Task 1]]`) when they gave none.

## Example

A complete `create_workbook` call that builds with no findings. Use its structure, not its content: every figure, name and date in your file comes from the person.

```json
{
  "filename": "office-move-tracker",
  "spec": {
    "locale": "en-US",
    "title": "Office move tracker",
    "sheets": [
      {
        "name": "Tasks",
        "title": false,
        "freeze": {"rows":4,"cols":0},
        "cells": [
          {"ref":"A1","value":"Office move tracker","role":"header"},
          {
            "ref": "A2",
            "value": "Pick a status from the list. A late task turns red; the counts on the right update.",
            "role": "note"
          },
          {"ref":"G4","value":"Status","role":"header"},
          {"ref":"H4","value":"Tasks","role":"header"},
          {"ref":"G5","value":"Not started","role":"label"},
          {"ref":"H5","formula":"=COUNTIFS($D$5:$D$9,G5)","role":"calc","style":{"numFmt":"#,##0"}},
          {"ref":"G6","value":"In progress","role":"label"},
          {"ref":"H6","formula":"=COUNTIFS($D$5:$D$9,G6)","role":"calc","style":{"numFmt":"#,##0"}},
          {"ref":"G7","value":"Done","role":"label"},
          {"ref":"H7","formula":"=COUNTIFS($D$5:$D$9,G7)","role":"calc","style":{"numFmt":"#,##0"}},
          {"ref":"G8","value":"Late","role":"label"},
          {
            "ref": "H8",
            "formula": "=COUNTIFS($E$5:$E$9,\"Late\")",
            "role": "calc",
            "style": {"numFmt":"#,##0"}
          }
        ],
        "tables": [
          {
            "name": "Tasks",
            "at": "A4",
            "banded": true,
            "columns": [
              {"header":"Task","width":32},
              {"header":"Owner","width":14},
              {"header":"Due","numFmt":"yyyy-mm-dd","width":12},
              {"header":"Status","width":14,"role":"input"},
              {"header":"Flag","width":8,"role":"calc"}
            ],
            "rows": [
              [
                "Sign the lease",
                "Facilities",
                "2027-02-15",
                "Done",
                {"formula":"IF(AND(D5<>\"Done\",C5<TODAY()),\"Late\",\"\")"}
              ],
              [
                "Order furniture",
                "Facilities",
                "2027-03-01",
                "In progress",
                {"formula":"IF(AND(D6<>\"Done\",C6<TODAY()),\"Late\",\"\")"}
              ],
              [
                "Move the network",
                "IT",
                "2027-03-10",
                "Not started",
                {"formula":"IF(AND(D7<>\"Done\",C7<TODAY()),\"Late\",\"\")"}
              ],
              [
                "Tell customers the new address",
                "Marketing",
                "2027-03-20",
                "Not started",
                {"formula":"IF(AND(D8<>\"Done\",C8<TODAY()),\"Late\",\"\")"}
              ],
              [
                "Hand back the old keys",
                "Facilities",
                "2027-03-31",
                "Not started",
                {"formula":"IF(AND(D9<>\"Done\",C9<TODAY()),\"Late\",\"\")"}
              ]
            ]
          }
        ],
        "validations": [
          {
            "range": "D5:D9",
            "type": "list",
            "values": ["Not started","In progress","Done"],
            "error": "Pick a status from the list"
          }
        ],
        "conditionalFormats": [
          {
            "range": "A5:E9",
            "rule": {"type":"formula","formula":"=$E5=\"Late\""},
            "style": {"fontColor":"C00000"}
          },
          {
            "range": "A5:E9",
            "rule": {"type":"formula","formula":"=$D5=\"Done\""},
            "style": {"fontColor":"7F7F7F"}
          }
        ]
      }
    ]
  }
}
```

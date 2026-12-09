# A financial model or forecast

Use this when: A forecast, budget, business plan, cash plan, pricing model or anything where numbers follow from assumptions over time.

A good model lets the person change one assumption and see every figure
move. Nothing in it is typed twice.

## Sheets, in this order

1. **Summary**: the 3-6 figures the person asked about, each a link to the
   model, and one chart of the main trend. Someone who reads only this sheet
   gets the answer.
2. **Inputs**: every assumption in its own labelled cell (role `input`), unit
   in the label, a source in the cell `note` when the person gave one. Name
   the cells (`names`) and use the names in formulas: `=B8*Price` reads
   better than `=B8*Inputs!$B$8`.
3. **Model**: time across the columns, one line per row, in the order money
   flows: volumes, revenue, costs, result, cash.
4. **Data** (only when there is raw data): a `table`, not loose cells.

## Building the model sheet

- The first month is an input; each later month is `=EDATE(prev,1)` with a
  date format (`mmm yy`). Never type twelve month labels.
- A balance that carries over (customers, cash, stock, debt) opens with the
  previous column's closing value: `C15 = B16`. Only the first column reads
  an input.
- Pick one sign rule and say it in the sheet note: costs negative and every
  result a `SUM`, or costs positive and the result `revenue - costs`.
- Add a `Total` column for flows (revenue, costs, cash flow), never for
  balances (closing cash, customers at the end).
- Excel functions over hand-built maths: `PMT`, `IPMT` and `PPMT` for a loan,
  `NPV` and `IRR` for an investment, `SUMIFS` for totals by group, `EDATE`
  for months, `ROUND` where people are counted.
- Mark the result the reader must watch: a `cellIs` rule that turns closing
  cash red below zero.

## Scenarios

When the person asks for cases (low, base, high), put the three values of
each changing assumption side by side on Inputs, add a case cell with a
`list` validation, and let one column pick the live value:
`=INDEX(C5:E5,MATCH($B$3,$C$4:$E$4,0))`. The model reads only that column.

## Before you deliver

- Read the computed values in the tool result row by row. Opening cash in
  month 2 must equal closing cash in month 1; customers at the end must be
  start + new - leaving.
- Recompute one month by hand from the inputs. If it differs, a formula reads
  the wrong cell.
- No figure the person did not give: an assumption they left out is a
  placeholder input (`[[Monthly churn, %]]`) and you list it in your reply.
- Preview the file and fix every ERROR and WARN.

## Example

A complete `create_workbook` call that builds with no findings. Use its structure, not its content: every figure, name and date in your file comes from the person.

```json
{
  "filename": "subscription-plan",
  "spec": {
    "locale": "en-US",
    "title": "Subscription plan, 12 months",
    "names": [
      {"name":"StartMonth","ref":"'Inputs'!$B$4"},
      {"name":"StartCustomers","ref":"'Inputs'!$B$5"},
      {"name":"NewPerMonth","ref":"'Inputs'!$B$6"},
      {"name":"Churn","ref":"'Inputs'!$B$7"},
      {"name":"Price","ref":"'Inputs'!$B$8"},
      {"name":"ServeShare","ref":"'Inputs'!$B$9"},
      {"name":"FixedCosts","ref":"'Inputs'!$B$10"},
      {"name":"OpeningCash","ref":"'Inputs'!$B$11"}
    ],
    "sheets": [
      {
        "name": "Summary",
        "title": false,
        "columns": [{"col":"A","width":34},{"col":"B","width":16}],
        "cells": [
          {"ref":"A1","value":"Subscription plan, 12 months: summary","role":"header"},
          {
            "ref": "A2",
            "value": "Every figure comes from the Model sheet; change the blue cells on Inputs.",
            "role": "note"
          },
          {"ref":"A4","value":"Customers at the end of month 12","role":"label"},
          {"ref":"B4","formula":"=Model!M8","role":"link","style":{"numFmt":"#,##0"}},
          {"ref":"A5","value":"Revenue over 12 months (USD)","role":"label"},
          {"ref":"B5","formula":"=Model!N10","role":"link","style":{"numFmt":"currency:USD:0"}},
          {"ref":"A6","value":"Net cash flow over 12 months (USD)","role":"label"},
          {"ref":"B6","formula":"=Model!N13","role":"link","style":{"numFmt":"currency:USD:0"}},
          {"ref":"A7","value":"Lowest closing cash (USD)","role":"label"},
          {
            "ref": "B7",
            "formula": "=MIN(Model!B16:M16)",
            "role": "calc",
            "style": {"numFmt":"currency:USD:0"}
          }
        ],
        "charts": [
          {
            "type": "column",
            "title": "Revenue by month (USD)",
            "anchor": "D3",
            "widthCols": 9,
            "heightRows": 16,
            "categories": "Model!$B$4:$M$4",
            "series": [{"name":"Revenue","values":"Model!$B$10:$M$10"}],
            "yAxis": {"numFmt":"currency:USD:0"},
            "legend": "none"
          }
        ]
      },
      {
        "name": "Inputs",
        "title": false,
        "columns": [{"col":"A","width":40},{"col":"B","width":14}],
        "cells": [
          {"ref":"A1","value":"Inputs","role":"header"},
          {
            "ref": "A2",
            "value": "Blue cells are the assumptions; the model and the summary update when you change them.",
            "role": "note"
          },
          {"ref":"A4","value":"First month","role":"label"},
          {"ref":"B4","value":"2027-01-01","role":"input","style":{"numFmt":"mmm yyyy"}},
          {"ref":"A5","value":"Customers at the start","role":"label"},
          {"ref":"B5","value":120,"role":"input","style":{"numFmt":"#,##0"}},
          {"ref":"A6","value":"New customers per month","role":"label"},
          {"ref":"B6","value":15,"role":"input","style":{"numFmt":"#,##0"}},
          {"ref":"A7","value":"Customers who leave each month (share)","role":"label"},
          {"ref":"B7","value":0.02,"role":"input","style":{"numFmt":"0.0%"}},
          {"ref":"A8","value":"Price per customer per month (USD)","role":"label"},
          {"ref":"B8","value":49,"role":"input","style":{"numFmt":"currency:USD:0"}},
          {"ref":"A9","value":"Cost to serve (share of revenue)","role":"label"},
          {"ref":"B9","value":0.18,"role":"input","style":{"numFmt":"0%"}},
          {"ref":"A10","value":"Fixed costs per month (USD)","role":"label"},
          {"ref":"B10","value":6500,"role":"input","style":{"numFmt":"currency:USD:0"}},
          {"ref":"A11","value":"Opening cash (USD)","role":"label"},
          {"ref":"B11","value":25000,"role":"input","style":{"numFmt":"currency:USD:0"}}
        ],
        "validations": [{"range":"B7","type":"decimal","min":0,"max":1,"error":"A share between 0% and 100%"}]
      },
      {
        "name": "Model",
        "title": false,
        "freeze": {"rows":4,"cols":1},
        "columns": [
          {"col":"A","width":30},
          {"col":"B","width":11},
          {"col":"C","width":11},
          {"col":"D","width":11},
          {"col":"E","width":11},
          {"col":"F","width":11},
          {"col":"G","width":11},
          {"col":"H","width":11},
          {"col":"I","width":11},
          {"col":"J","width":11},
          {"col":"K","width":11},
          {"col":"L","width":11},
          {"col":"M","width":11},
          {"col":"N","width":13}
        ],
        "cells": [
          {"ref":"A1","value":"Monthly model","role":"header"},
          {
            "ref": "A2",
            "value": "Costs are negative. Net cash flow = revenue + cost to serve + fixed costs.",
            "role": "note"
          },
          {"ref":"A4","value":"Month","role":"header"},
          {"ref":"B4","formula":"=StartMonth","role":"header","style":{"numFmt":"mmm yy"}},
          {"ref":"C4","formula":"=EDATE(B4,1)","role":"header","style":{"numFmt":"mmm yy"}},
          {"ref":"D4","formula":"=EDATE(C4,1)","role":"header","style":{"numFmt":"mmm yy"}},
          {"ref":"E4","formula":"=EDATE(D4,1)","role":"header","style":{"numFmt":"mmm yy"}},
          {"ref":"F4","formula":"=EDATE(E4,1)","role":"header","style":{"numFmt":"mmm yy"}},
          {"ref":"G4","formula":"=EDATE(F4,1)","role":"header","style":{"numFmt":"mmm yy"}},
          {"ref":"H4","formula":"=EDATE(G4,1)","role":"header","style":{"numFmt":"mmm yy"}},
          {"ref":"I4","formula":"=EDATE(H4,1)","role":"header","style":{"numFmt":"mmm yy"}},
          {"ref":"J4","formula":"=EDATE(I4,1)","role":"header","style":{"numFmt":"mmm yy"}},
          {"ref":"K4","formula":"=EDATE(J4,1)","role":"header","style":{"numFmt":"mmm yy"}},
          {"ref":"L4","formula":"=EDATE(K4,1)","role":"header","style":{"numFmt":"mmm yy"}},
          {"ref":"M4","formula":"=EDATE(L4,1)","role":"header","style":{"numFmt":"mmm yy"}},
          {"ref":"N4","value":"Total","role":"header"},
          {"ref":"A5","value":"Customers at the start","role":"label"},
          {"ref":"B5","formula":"=StartCustomers","role":"calc","style":{"numFmt":"#,##0"}},
          {"ref":"C5","formula":"=B8","role":"calc","style":{"numFmt":"#,##0"}},
          {"ref":"D5","formula":"=C8","role":"calc","style":{"numFmt":"#,##0"}},
          {"ref":"E5","formula":"=D8","role":"calc","style":{"numFmt":"#,##0"}},
          {"ref":"F5","formula":"=E8","role":"calc","style":{"numFmt":"#,##0"}},
          {"ref":"G5","formula":"=F8","role":"calc","style":{"numFmt":"#,##0"}},
          {"ref":"H5","formula":"=G8","role":"calc","style":{"numFmt":"#,##0"}},
          {"ref":"I5","formula":"=H8","role":"calc","style":{"numFmt":"#,##0"}},
          {"ref":"J5","formula":"=I8","role":"calc","style":{"numFmt":"#,##0"}},
          {"ref":"K5","formula":"=J8","role":"calc","style":{"numFmt":"#,##0"}},
          {"ref":"L5","formula":"=K8","role":"calc","style":{"numFmt":"#,##0"}},
          {"ref":"M5","formula":"=L8","role":"calc","style":{"numFmt":"#,##0"}},
          {"ref":"A6","value":"New customers","role":"label"},
          {"ref":"B6","formula":"=NewPerMonth","role":"calc","style":{"numFmt":"#,##0"}},
          {"ref":"C6","formula":"=NewPerMonth","role":"calc","style":{"numFmt":"#,##0"}},
          {"ref":"D6","formula":"=NewPerMonth","role":"calc","style":{"numFmt":"#,##0"}},
          {"ref":"E6","formula":"=NewPerMonth","role":"calc","style":{"numFmt":"#,##0"}},
          {"ref":"F6","formula":"=NewPerMonth","role":"calc","style":{"numFmt":"#,##0"}},
          {"ref":"G6","formula":"=NewPerMonth","role":"calc","style":{"numFmt":"#,##0"}},
          {"ref":"H6","formula":"=NewPerMonth","role":"calc","style":{"numFmt":"#,##0"}},
          {"ref":"I6","formula":"=NewPerMonth","role":"calc","style":{"numFmt":"#,##0"}},
          {"ref":"J6","formula":"=NewPerMonth","role":"calc","style":{"numFmt":"#,##0"}},
          {"ref":"K6","formula":"=NewPerMonth","role":"calc","style":{"numFmt":"#,##0"}},
          {"ref":"L6","formula":"=NewPerMonth","role":"calc","style":{"numFmt":"#,##0"}},
          {"ref":"M6","formula":"=NewPerMonth","role":"calc","style":{"numFmt":"#,##0"}},
          {"ref":"A7","value":"Customers who leave","role":"label"},
          {"ref":"B7","formula":"=-ROUND(B5*Churn,0)","role":"calc","style":{"numFmt":"#,##0"}},
          {"ref":"C7","formula":"=-ROUND(C5*Churn,0)","role":"calc","style":{"numFmt":"#,##0"}},
          {"ref":"D7","formula":"=-ROUND(D5*Churn,0)","role":"calc","style":{"numFmt":"#,##0"}},
          {"ref":"E7","formula":"=-ROUND(E5*Churn,0)","role":"calc","style":{"numFmt":"#,##0"}},
          {"ref":"F7","formula":"=-ROUND(F5*Churn,0)","role":"calc","style":{"numFmt":"#,##0"}},
          {"ref":"G7","formula":"=-ROUND(G5*Churn,0)","role":"calc","style":{"numFmt":"#,##0"}},
          {"ref":"H7","formula":"=-ROUND(H5*Churn,0)","role":"calc","style":{"numFmt":"#,##0"}},
          {"ref":"I7","formula":"=-ROUND(I5*Churn,0)","role":"calc","style":{"numFmt":"#,##0"}},
          {"ref":"J7","formula":"=-ROUND(J5*Churn,0)","role":"calc","style":{"numFmt":"#,##0"}},
          {"ref":"K7","formula":"=-ROUND(K5*Churn,0)","role":"calc","style":{"numFmt":"#,##0"}},
          {"ref":"L7","formula":"=-ROUND(L5*Churn,0)","role":"calc","style":{"numFmt":"#,##0"}},
          {"ref":"M7","formula":"=-ROUND(M5*Churn,0)","role":"calc","style":{"numFmt":"#,##0"}},
          {"ref":"A8","value":"Customers at the end","role":"total"},
          {"ref":"B8","formula":"=SUM(B5:B7)","role":"total","style":{"numFmt":"#,##0"}},
          {"ref":"C8","formula":"=SUM(C5:C7)","role":"total","style":{"numFmt":"#,##0"}},
          {"ref":"D8","formula":"=SUM(D5:D7)","role":"total","style":{"numFmt":"#,##0"}},
          {"ref":"E8","formula":"=SUM(E5:E7)","role":"total","style":{"numFmt":"#,##0"}},
          {"ref":"F8","formula":"=SUM(F5:F7)","role":"total","style":{"numFmt":"#,##0"}},
          {"ref":"G8","formula":"=SUM(G5:G7)","role":"total","style":{"numFmt":"#,##0"}},
          {"ref":"H8","formula":"=SUM(H5:H7)","role":"total","style":{"numFmt":"#,##0"}},
          {"ref":"I8","formula":"=SUM(I5:I7)","role":"total","style":{"numFmt":"#,##0"}},
          {"ref":"J8","formula":"=SUM(J5:J7)","role":"total","style":{"numFmt":"#,##0"}},
          {"ref":"K8","formula":"=SUM(K5:K7)","role":"total","style":{"numFmt":"#,##0"}},
          {"ref":"L8","formula":"=SUM(L5:L7)","role":"total","style":{"numFmt":"#,##0"}},
          {"ref":"M8","formula":"=SUM(M5:M7)","role":"total","style":{"numFmt":"#,##0"}},
          {"ref":"A10","value":"Revenue (USD)","role":"label"},
          {"ref":"B10","formula":"=B8*Price","role":"calc","style":{"numFmt":"currency:USD:0"}},
          {"ref":"C10","formula":"=C8*Price","role":"calc","style":{"numFmt":"currency:USD:0"}},
          {"ref":"D10","formula":"=D8*Price","role":"calc","style":{"numFmt":"currency:USD:0"}},
          {"ref":"E10","formula":"=E8*Price","role":"calc","style":{"numFmt":"currency:USD:0"}},
          {"ref":"F10","formula":"=F8*Price","role":"calc","style":{"numFmt":"currency:USD:0"}},
          {"ref":"G10","formula":"=G8*Price","role":"calc","style":{"numFmt":"currency:USD:0"}},
          {"ref":"H10","formula":"=H8*Price","role":"calc","style":{"numFmt":"currency:USD:0"}},
          {"ref":"I10","formula":"=I8*Price","role":"calc","style":{"numFmt":"currency:USD:0"}},
          {"ref":"J10","formula":"=J8*Price","role":"calc","style":{"numFmt":"currency:USD:0"}},
          {"ref":"K10","formula":"=K8*Price","role":"calc","style":{"numFmt":"currency:USD:0"}},
          {"ref":"L10","formula":"=L8*Price","role":"calc","style":{"numFmt":"currency:USD:0"}},
          {"ref":"M10","formula":"=M8*Price","role":"calc","style":{"numFmt":"currency:USD:0"}},
          {"ref":"N10","formula":"=SUM(B10:M10)","role":"calc","style":{"numFmt":"currency:USD:0"}},
          {"ref":"A11","value":"Cost to serve (USD)","role":"label"},
          {
            "ref": "B11",
            "formula": "=-B10*ServeShare",
            "role": "calc",
            "style": {"numFmt":"currency:USD:0"}
          },
          {
            "ref": "C11",
            "formula": "=-C10*ServeShare",
            "role": "calc",
            "style": {"numFmt":"currency:USD:0"}
          },
          {
            "ref": "D11",
            "formula": "=-D10*ServeShare",
            "role": "calc",
            "style": {"numFmt":"currency:USD:0"}
          },
          {
            "ref": "E11",
            "formula": "=-E10*ServeShare",
            "role": "calc",
            "style": {"numFmt":"currency:USD:0"}
          },
          {
            "ref": "F11",
            "formula": "=-F10*ServeShare",
            "role": "calc",
            "style": {"numFmt":"currency:USD:0"}
          },
          {
            "ref": "G11",
            "formula": "=-G10*ServeShare",
            "role": "calc",
            "style": {"numFmt":"currency:USD:0"}
          },
          {
            "ref": "H11",
            "formula": "=-H10*ServeShare",
            "role": "calc",
            "style": {"numFmt":"currency:USD:0"}
          },
          {
            "ref": "I11",
            "formula": "=-I10*ServeShare",
            "role": "calc",
            "style": {"numFmt":"currency:USD:0"}
          },
          {
            "ref": "J11",
            "formula": "=-J10*ServeShare",
            "role": "calc",
            "style": {"numFmt":"currency:USD:0"}
          },
          {
            "ref": "K11",
            "formula": "=-K10*ServeShare",
            "role": "calc",
            "style": {"numFmt":"currency:USD:0"}
          },
          {
            "ref": "L11",
            "formula": "=-L10*ServeShare",
            "role": "calc",
            "style": {"numFmt":"currency:USD:0"}
          },
          {
            "ref": "M11",
            "formula": "=-M10*ServeShare",
            "role": "calc",
            "style": {"numFmt":"currency:USD:0"}
          },
          {"ref":"N11","formula":"=SUM(B11:M11)","role":"calc","style":{"numFmt":"currency:USD:0"}},
          {"ref":"A12","value":"Fixed costs (USD)","role":"label"},
          {"ref":"B12","formula":"=-FixedCosts","role":"calc","style":{"numFmt":"currency:USD:0"}},
          {"ref":"C12","formula":"=-FixedCosts","role":"calc","style":{"numFmt":"currency:USD:0"}},
          {"ref":"D12","formula":"=-FixedCosts","role":"calc","style":{"numFmt":"currency:USD:0"}},
          {"ref":"E12","formula":"=-FixedCosts","role":"calc","style":{"numFmt":"currency:USD:0"}},
          {"ref":"F12","formula":"=-FixedCosts","role":"calc","style":{"numFmt":"currency:USD:0"}},
          {"ref":"G12","formula":"=-FixedCosts","role":"calc","style":{"numFmt":"currency:USD:0"}},
          {"ref":"H12","formula":"=-FixedCosts","role":"calc","style":{"numFmt":"currency:USD:0"}},
          {"ref":"I12","formula":"=-FixedCosts","role":"calc","style":{"numFmt":"currency:USD:0"}},
          {"ref":"J12","formula":"=-FixedCosts","role":"calc","style":{"numFmt":"currency:USD:0"}},
          {"ref":"K12","formula":"=-FixedCosts","role":"calc","style":{"numFmt":"currency:USD:0"}},
          {"ref":"L12","formula":"=-FixedCosts","role":"calc","style":{"numFmt":"currency:USD:0"}},
          {"ref":"M12","formula":"=-FixedCosts","role":"calc","style":{"numFmt":"currency:USD:0"}},
          {"ref":"N12","formula":"=SUM(B12:M12)","role":"calc","style":{"numFmt":"currency:USD:0"}},
          {"ref":"A13","value":"Net cash flow (USD)","role":"total"},
          {"ref":"B13","formula":"=SUM(B10:B12)","role":"total","style":{"numFmt":"currency:USD:0"}},
          {"ref":"C13","formula":"=SUM(C10:C12)","role":"total","style":{"numFmt":"currency:USD:0"}},
          {"ref":"D13","formula":"=SUM(D10:D12)","role":"total","style":{"numFmt":"currency:USD:0"}},
          {"ref":"E13","formula":"=SUM(E10:E12)","role":"total","style":{"numFmt":"currency:USD:0"}},
          {"ref":"F13","formula":"=SUM(F10:F12)","role":"total","style":{"numFmt":"currency:USD:0"}},
          {"ref":"G13","formula":"=SUM(G10:G12)","role":"total","style":{"numFmt":"currency:USD:0"}},
          {"ref":"H13","formula":"=SUM(H10:H12)","role":"total","style":{"numFmt":"currency:USD:0"}},
          {"ref":"I13","formula":"=SUM(I10:I12)","role":"total","style":{"numFmt":"currency:USD:0"}},
          {"ref":"J13","formula":"=SUM(J10:J12)","role":"total","style":{"numFmt":"currency:USD:0"}},
          {"ref":"K13","formula":"=SUM(K10:K12)","role":"total","style":{"numFmt":"currency:USD:0"}},
          {"ref":"L13","formula":"=SUM(L10:L12)","role":"total","style":{"numFmt":"currency:USD:0"}},
          {"ref":"M13","formula":"=SUM(M10:M12)","role":"total","style":{"numFmt":"currency:USD:0"}},
          {"ref":"N13","formula":"=SUM(B13:M13)","role":"total","style":{"numFmt":"currency:USD:0"}},
          {"ref":"A15","value":"Opening cash (USD)","role":"label"},
          {"ref":"B15","formula":"=OpeningCash","role":"calc","style":{"numFmt":"currency:USD:0"}},
          {"ref":"C15","formula":"=B16","role":"calc","style":{"numFmt":"currency:USD:0"}},
          {"ref":"D15","formula":"=C16","role":"calc","style":{"numFmt":"currency:USD:0"}},
          {"ref":"E15","formula":"=D16","role":"calc","style":{"numFmt":"currency:USD:0"}},
          {"ref":"F15","formula":"=E16","role":"calc","style":{"numFmt":"currency:USD:0"}},
          {"ref":"G15","formula":"=F16","role":"calc","style":{"numFmt":"currency:USD:0"}},
          {"ref":"H15","formula":"=G16","role":"calc","style":{"numFmt":"currency:USD:0"}},
          {"ref":"I15","formula":"=H16","role":"calc","style":{"numFmt":"currency:USD:0"}},
          {"ref":"J15","formula":"=I16","role":"calc","style":{"numFmt":"currency:USD:0"}},
          {"ref":"K15","formula":"=J16","role":"calc","style":{"numFmt":"currency:USD:0"}},
          {"ref":"L15","formula":"=K16","role":"calc","style":{"numFmt":"currency:USD:0"}},
          {"ref":"M15","formula":"=L16","role":"calc","style":{"numFmt":"currency:USD:0"}},
          {"ref":"A16","value":"Closing cash (USD)","role":"total"},
          {"ref":"B16","formula":"=B15+B13","role":"total","style":{"numFmt":"currency:USD:0"}},
          {"ref":"C16","formula":"=C15+C13","role":"total","style":{"numFmt":"currency:USD:0"}},
          {"ref":"D16","formula":"=D15+D13","role":"total","style":{"numFmt":"currency:USD:0"}},
          {"ref":"E16","formula":"=E15+E13","role":"total","style":{"numFmt":"currency:USD:0"}},
          {"ref":"F16","formula":"=F15+F13","role":"total","style":{"numFmt":"currency:USD:0"}},
          {"ref":"G16","formula":"=G15+G13","role":"total","style":{"numFmt":"currency:USD:0"}},
          {"ref":"H16","formula":"=H15+H13","role":"total","style":{"numFmt":"currency:USD:0"}},
          {"ref":"I16","formula":"=I15+I13","role":"total","style":{"numFmt":"currency:USD:0"}},
          {"ref":"J16","formula":"=J15+J13","role":"total","style":{"numFmt":"currency:USD:0"}},
          {"ref":"K16","formula":"=K15+K13","role":"total","style":{"numFmt":"currency:USD:0"}},
          {"ref":"L16","formula":"=L15+L13","role":"total","style":{"numFmt":"currency:USD:0"}},
          {"ref":"M16","formula":"=M15+M13","role":"total","style":{"numFmt":"currency:USD:0"}}
        ],
        "conditionalFormats": [
          {
            "range": "B16:M16",
            "rule": {"type":"cellIs","operator":"lt","value":0},
            "style": {"fontColor":"C00000","bold":true}
          }
        ]
      }
    ]
  }
}
```

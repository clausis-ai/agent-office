# Analysing a list of records

Use this when: Sales, orders, expenses, survey answers, logs or any list of records the person wants summed, compared, ranked or charted.

The records stay as they are on their own sheet; the summary is formulas
over them, so new rows update it.

## Sheets

1. **Summary**: one small table per question ("revenue by region", "orders by
   month"), each with a total row, then one chart for the comparison that
   matters most. The title of the chart says what to see.
2. **Data**: the records as a `table` with a header row and banding. Keep the
   person's columns and order; add calculated columns at the right
   (`Amount = Units x Unit price` as a formula).

## Formulas

- Totals by group: `SUMIFS`, `COUNTIFS`, `AVERAGEIFS` over absolute ranges of
  the data sheet: `=SUMIFS(Orders!$F$5:$F$28,Orders!$B$5:$B$28,A5)`.
- Totals by month from dates: add a `Month` column to the data
  (`=DATE(YEAR(A5),MONTH(A5),1)`), then `SUMIFS` on it.
- Shares: divide by the total cell, guarded: `=IF($C$9=0,0,C5/$C$9)`.
- Top items: sort the summary rows by value yourself when you write them,
  or rank with `LARGE` and look up the label with `INDEX`/`MATCH`.
- Never paste a number you worked out from the data: every summary figure is
  a formula, so it stays right when the data changes.

## Making it readable

- Freeze the header row of the data (`freeze`).
- Use a `dataBar` on the values of a summary table, a `colorScale` on a
  matrix (region x month), and a row rule (`formula`) for flags such as
  "over budget".
- Bar charts for categories with long names, column charts for months, a line
  for many points. One series per chart unless the comparison is the point.

## More than a few hundred rows

Write the rows to a CSV file first and set `rowsFrom` on the table, with
`rows: []`. Never paste thousands of rows into the spec.

## Before you deliver

Check that the summary total equals the total of the data (the counts and the
sum of the amount column), then preview.

## Example

A complete `create_workbook` call that builds with no findings. Use its structure, not its content: every figure, name and date in your file comes from the person.

```json
{
  "filename": "orders-q1",
  "spec": {
    "locale": "en-US",
    "title": "Orders, January to March 2027",
    "sheets": [
      {
        "name": "Summary",
        "title": false,
        "columns": [
          {"col":"A","width":16},
          {"col":"B","width":12},
          {"col":"C","width":16},
          {"col":"D","width":14}
        ],
        "cells": [
          {"ref":"A1","value":"Orders by region, January to March 2027","role":"header"},
          {
            "ref": "A2",
            "value": "Totals are SUMIFS over the Orders sheet; add rows there and they update.",
            "role": "note"
          },
          {"ref":"A4","value":"Region","role":"header"},
          {"ref":"B4","value":"Orders","role":"header"},
          {"ref":"C4","value":"Revenue (USD)","role":"header"},
          {"ref":"D4","value":"Share","role":"header"},
          {"ref":"A5","value":"North","role":"label"},
          {
            "ref": "B5",
            "formula": "=COUNTIFS(Orders!$B$5:$B$28,A5)",
            "role": "calc",
            "style": {"numFmt":"#,##0"}
          },
          {
            "ref": "C5",
            "formula": "=SUMIFS(Orders!$F$5:$F$28,Orders!$B$5:$B$28,A5)",
            "role": "calc",
            "style": {"numFmt":"currency:USD:0"}
          },
          {"ref":"D5","formula":"=IF($C$9=0,0,C5/$C$9)","role":"calc","style":{"numFmt":"0%"}},
          {"ref":"A6","value":"South","role":"label"},
          {
            "ref": "B6",
            "formula": "=COUNTIFS(Orders!$B$5:$B$28,A6)",
            "role": "calc",
            "style": {"numFmt":"#,##0"}
          },
          {
            "ref": "C6",
            "formula": "=SUMIFS(Orders!$F$5:$F$28,Orders!$B$5:$B$28,A6)",
            "role": "calc",
            "style": {"numFmt":"currency:USD:0"}
          },
          {"ref":"D6","formula":"=IF($C$9=0,0,C6/$C$9)","role":"calc","style":{"numFmt":"0%"}},
          {"ref":"A7","value":"East","role":"label"},
          {
            "ref": "B7",
            "formula": "=COUNTIFS(Orders!$B$5:$B$28,A7)",
            "role": "calc",
            "style": {"numFmt":"#,##0"}
          },
          {
            "ref": "C7",
            "formula": "=SUMIFS(Orders!$F$5:$F$28,Orders!$B$5:$B$28,A7)",
            "role": "calc",
            "style": {"numFmt":"currency:USD:0"}
          },
          {"ref":"D7","formula":"=IF($C$9=0,0,C7/$C$9)","role":"calc","style":{"numFmt":"0%"}},
          {"ref":"A8","value":"West","role":"label"},
          {
            "ref": "B8",
            "formula": "=COUNTIFS(Orders!$B$5:$B$28,A8)",
            "role": "calc",
            "style": {"numFmt":"#,##0"}
          },
          {
            "ref": "C8",
            "formula": "=SUMIFS(Orders!$F$5:$F$28,Orders!$B$5:$B$28,A8)",
            "role": "calc",
            "style": {"numFmt":"currency:USD:0"}
          },
          {"ref":"D8","formula":"=IF($C$9=0,0,C8/$C$9)","role":"calc","style":{"numFmt":"0%"}},
          {"ref":"A9","value":"Total","role":"total"},
          {"ref":"B9","formula":"=SUM(B5:B8)","role":"total","style":{"numFmt":"#,##0"}},
          {"ref":"C9","formula":"=SUM(C5:C8)","role":"total","style":{"numFmt":"currency:USD:0"}},
          {"ref":"D9","formula":"=SUM(D5:D8)","role":"total","style":{"numFmt":"0%"}}
        ],
        "conditionalFormats": [{"range":"C5:C8","rule":{"type":"dataBar","color":"5B9BD5"}}],
        "charts": [
          {
            "type": "bar",
            "title": "Revenue by region (USD)",
            "anchor": "F3",
            "widthCols": 8,
            "heightRows": 14,
            "categories": "Summary!$A$5:$A$8",
            "series": [{"name":"Revenue","values":"Summary!$C$5:$C$8"}],
            "yAxis": {"numFmt":"currency:USD:0"},
            "legend": "none"
          }
        ]
      },
      {
        "name": "Orders",
        "title": false,
        "freeze": {"rows":4,"cols":0},
        "cells": [
          {"ref":"A1","value":"Order lines","role":"header"},
          {"ref":"A2","value":"One row per order line. Amount = units x unit price.","role":"note"}
        ],
        "tables": [
          {
            "name": "Orders",
            "at": "A4",
            "banded": true,
            "columns": [
              {"header":"Date","numFmt":"yyyy-mm-dd","width":12},
              {"header":"Region","width":10},
              {"header":"Product","width":12},
              {"header":"Units","numFmt":"#,##0","role":"input","width":8},
              {"header":"Unit price (USD)","numFmt":"currency:USD:0","role":"input","width":16},
              {"header":"Amount (USD)","numFmt":"currency:USD:0","role":"calc","width":14}
            ],
            "rows": [
              ["2027-01-01","North","Starter",1,29,{"formula":"D5*E5"}],
              ["2027-02-08","South","Team",6,79,{"formula":"D6*E6"}],
              ["2027-03-15","East","Business",2,199,{"formula":"D7*E7"}],
              ["2027-01-22","West","Starter",7,29,{"formula":"D8*E8"}],
              ["2027-02-01","North","Team",3,79,{"formula":"D9*E9"}],
              ["2027-03-08","South","Business",8,199,{"formula":"D10*E10"}],
              ["2027-01-15","East","Starter",4,29,{"formula":"D11*E11"}],
              ["2027-02-22","West","Team",9,79,{"formula":"D12*E12"}],
              ["2027-03-01","North","Business",5,199,{"formula":"D13*E13"}],
              ["2027-01-08","South","Starter",1,29,{"formula":"D14*E14"}],
              ["2027-02-15","East","Team",6,79,{"formula":"D15*E15"}],
              ["2027-03-22","West","Business",2,199,{"formula":"D16*E16"}],
              ["2027-01-01","North","Starter",7,29,{"formula":"D17*E17"}],
              ["2027-02-08","South","Team",3,79,{"formula":"D18*E18"}],
              ["2027-03-15","East","Business",8,199,{"formula":"D19*E19"}],
              ["2027-01-22","West","Starter",4,29,{"formula":"D20*E20"}],
              ["2027-02-01","North","Team",9,79,{"formula":"D21*E21"}],
              ["2027-03-08","South","Business",5,199,{"formula":"D22*E22"}],
              ["2027-01-15","East","Starter",1,29,{"formula":"D23*E23"}],
              ["2027-02-22","West","Team",6,79,{"formula":"D24*E24"}],
              ["2027-03-01","North","Business",2,199,{"formula":"D25*E25"}],
              ["2027-01-08","South","Starter",7,29,{"formula":"D26*E26"}],
              ["2027-02-15","East","Team",3,79,{"formula":"D27*E27"}],
              ["2027-03-22","West","Business",8,199,{"formula":"D28*E28"}]
            ]
          }
        ]
      }
    ]
  }
}
```

// Specs our agent sent in the blind benchmark of 2026-11-22 (brief -> tool call),
// copied verbatim from the eval traces. The engine-gap tests reproduce from them.

import type { DeckSpecInput, DocumentSpecInput, WorkbookSpecInput } from "@vatsonai/office-spec";

/** cash-flow-plan: create_workbook */
export const cashFlowPlan: WorkbookSpecInput = {
 "version": 1,
 "title": "Bike Shop Cash Plan Jan–Jun 2027",
 "sheets": [
  {
   "name": "Cash Plan",
   "freeze": {
    "rows": 1,
    "cols": 1
   },
   "columns": [
    {
     "col": "A",
     "width": 28
    },
    {
     "col": "B",
     "width": 16
    },
    {
     "col": "C",
     "width": 16
    },
    {
     "col": "D",
     "width": 16
    },
    {
     "col": "E",
     "width": 16
    },
    {
     "col": "F",
     "width": 16
    },
    {
     "col": "G",
     "width": 16
    },
    {
     "col": "H",
     "width": 16
    }
   ],
   "cells": [
    {
     "ref": "A1",
     "value": "",
     "role": "header"
    },
    {
     "ref": "B1",
     "value": "Jan",
     "role": "header"
    },
    {
     "ref": "C1",
     "value": "Feb",
     "role": "header"
    },
    {
     "ref": "D1",
     "value": "Mar",
     "role": "header"
    },
    {
     "ref": "E1",
     "value": "Apr",
     "role": "header"
    },
    {
     "ref": "F1",
     "value": "May",
     "role": "header"
    },
    {
     "ref": "G1",
     "value": "Jun",
     "role": "header"
    },
    {
     "ref": "H1",
     "value": "Total",
     "role": "header"
    },
    {
     "ref": "A3",
     "value": "Assumptions",
     "role": "header",
     "style": {
      "bold": true,
      "fontSize": 11
     }
    },
    {
     "ref": "A4",
     "value": "Opening cash ($)",
     "role": "label"
    },
    {
     "ref": "B4",
     "value": 40000,
     "role": "input",
     "style": {
      "numFmt": "#,##0",
      "fill": "FFF9C4"
     },
     "note": "Cash on hand at 1 Jan 2027"
    },
    {
     "ref": "A5",
     "value": "Starting monthly sales ($)",
     "role": "label"
    },
    {
     "ref": "B5",
     "value": 52000,
     "role": "input",
     "style": {
      "numFmt": "#,##0",
      "fill": "FFF9C4"
     },
     "note": "January sales figure"
    },
    {
     "ref": "A6",
     "value": "Monthly sales growth",
     "role": "label"
    },
    {
     "ref": "B6",
     "value": 0.04,
     "role": "input",
     "style": {
      "numFmt": "0.0%",
      "fill": "FFF9C4"
     },
     "note": "Month-over-month growth rate"
    },
    {
     "ref": "A7",
     "value": "Materials (% of sales)",
     "role": "label"
    },
    {
     "ref": "B7",
     "value": 0.38,
     "role": "input",
     "style": {
      "numFmt": "0.0%",
      "fill": "FFF9C4"
     },
     "note": "Cost of materials as share of sales"
    },
    {
     "ref": "A8",
     "value": "Rent & salaries ($/mo)",
     "role": "label"
    },
    {
     "ref": "B8",
     "value": 21000,
     "role": "input",
     "style": {
      "numFmt": "#,##0",
      "fill": "FFF9C4"
     },
     "note": "Fixed monthly overhead"
    },
    {
     "ref": "A10",
     "value": "Cash flow",
     "role": "header",
     "style": {
      "bold": true,
      "fontSize": 11
     }
    },
    {
     "ref": "A11",
     "value": "Opening cash",
     "role": "label"
    },
    {
     "ref": "B11",
     "formula": "B4",
     "role": "calc",
     "style": {
      "numFmt": "$#,##0"
     }
    },
    {
     "ref": "C11",
     "formula": "B15",
     "role": "calc",
     "style": {
      "numFmt": "$#,##0"
     }
    },
    {
     "ref": "D11",
     "formula": "C15",
     "role": "calc",
     "style": {
      "numFmt": "$#,##0"
     }
    },
    {
     "ref": "E11",
     "formula": "D15",
     "role": "calc",
     "style": {
      "numFmt": "$#,##0"
     }
    },
    {
     "ref": "F11",
     "formula": "E15",
     "role": "calc",
     "style": {
      "numFmt": "$#,##0"
     }
    },
    {
     "ref": "G11",
     "formula": "F15",
     "role": "calc",
     "style": {
      "numFmt": "$#,##0"
     }
    },
    {
     "ref": "A12",
     "value": "Sales",
     "role": "label"
    },
    {
     "ref": "B12",
     "formula": "B5",
     "role": "calc",
     "style": {
      "numFmt": "$#,##0"
     }
    },
    {
     "ref": "C12",
     "formula": "B12*(1+$B$6)",
     "role": "calc",
     "style": {
      "numFmt": "$#,##0"
     }
    },
    {
     "ref": "D12",
     "formula": "C12*(1+$B$6)",
     "role": "calc",
     "style": {
      "numFmt": "$#,##0"
     }
    },
    {
     "ref": "E12",
     "formula": "D12*(1+$B$6)",
     "role": "calc",
     "style": {
      "numFmt": "$#,##0"
     }
    },
    {
     "ref": "F12",
     "formula": "E12*(1+$B$6)",
     "role": "calc",
     "style": {
      "numFmt": "$#,##0"
     }
    },
    {
     "ref": "G12",
     "formula": "F12*(1+$B$6)",
     "role": "calc",
     "style": {
      "numFmt": "$#,##0"
     }
    },
    {
     "ref": "H12",
     "formula": "SUM(B12:G12)",
     "role": "total",
     "style": {
      "numFmt": "$#,##0",
      "bold": true
     }
    },
    {
     "ref": "A13",
     "value": "Materials",
     "role": "label"
    },
    {
     "ref": "B13",
     "formula": "B12*$B$7",
     "role": "calc",
     "style": {
      "numFmt": "$#,##0"
     }
    },
    {
     "ref": "C13",
     "formula": "C12*$B$7",
     "role": "calc",
     "style": {
      "numFmt": "$#,##0"
     }
    },
    {
     "ref": "D13",
     "formula": "D12*$B$7",
     "role": "calc",
     "style": {
      "numFmt": "$#,##0"
     }
    },
    {
     "ref": "E13",
     "formula": "E12*$B$7",
     "role": "calc",
     "style": {
      "numFmt": "$#,##0"
     }
    },
    {
     "ref": "F13",
     "formula": "F12*$B$7",
     "role": "calc",
     "style": {
      "numFmt": "$#,##0"
     }
    },
    {
     "ref": "G13",
     "formula": "G12*$B$7",
     "role": "calc",
     "style": {
      "numFmt": "$#,##0"
     }
    },
    {
     "ref": "H13",
     "formula": "SUM(B13:G13)",
     "role": "total",
     "style": {
      "numFmt": "$#,##0",
      "bold": true
     }
    },
    {
     "ref": "A14",
     "value": "Rent & salaries",
     "role": "label"
    },
    {
     "ref": "B14",
     "formula": "$B$8",
     "role": "calc",
     "style": {
      "numFmt": "$#,##0"
     }
    },
    {
     "ref": "C14",
     "formula": "$B$8",
     "role": "calc",
     "style": {
      "numFmt": "$#,##0"
     }
    },
    {
     "ref": "D14",
     "formula": "$B$8",
     "role": "calc",
     "style": {
      "numFmt": "$#,##0"
     }
    },
    {
     "ref": "E14",
     "formula": "$B$8",
     "role": "calc",
     "style": {
      "numFmt": "$#,##0"
     }
    },
    {
     "ref": "F14",
     "formula": "$B$8",
     "role": "calc",
     "style": {
      "numFmt": "$#,##0"
     }
    },
    {
     "ref": "G14",
     "formula": "$B$8",
     "role": "calc",
     "style": {
      "numFmt": "$#,##0"
     }
    },
    {
     "ref": "H14",
     "formula": "SUM(B14:G14)",
     "role": "total",
     "style": {
      "numFmt": "$#,##0",
      "bold": true
     }
    },
    {
     "ref": "A15",
     "value": "Closing cash",
     "role": "label",
     "style": {
      "bold": true,
      "border": "topBottom"
     }
    },
    {
     "ref": "B15",
     "formula": "B11+B12-B13-B14",
     "role": "total",
     "style": {
      "numFmt": "$#,##0",
      "bold": true,
      "border": "topBottom"
     }
    },
    {
     "ref": "C15",
     "formula": "C11+C12-C13-C14",
     "role": "total",
     "style": {
      "numFmt": "$#,##0",
      "bold": true,
      "border": "topBottom"
     }
    },
    {
     "ref": "D15",
     "formula": "D11+D12-D13-D14",
     "role": "total",
     "style": {
      "numFmt": "$#,##0",
      "bold": true,
      "border": "topBottom"
     }
    },
    {
     "ref": "E15",
     "formula": "E11+E12-E13-E14",
     "role": "total",
     "style": {
      "numFmt": "$#,##0",
      "bold": true,
      "border": "topBottom"
     }
    },
    {
     "ref": "F15",
     "formula": "F11+F12-F13-F14",
     "role": "total",
     "style": {
      "numFmt": "$#,##0",
      "bold": true,
      "border": "topBottom"
     }
    },
    {
     "ref": "G15",
     "formula": "G11+G12-G13-G14",
     "role": "total",
     "style": {
      "numFmt": "$#,##0",
      "bold": true,
      "border": "topBottom"
     }
    },
    {
     "ref": "H15",
     "value": "",
     "role": "label",
     "style": {
      "border": "topBottom"
     }
    },
    {
     "ref": "A17",
     "value": "Net cash flow",
     "role": "label"
    },
    {
     "ref": "B17",
     "formula": "B12-B13-B14",
     "role": "calc",
     "style": {
      "numFmt": "$#,##0"
     }
    },
    {
     "ref": "C17",
     "formula": "C12-C13-C14",
     "role": "calc",
     "style": {
      "numFmt": "$#,##0"
     }
    },
    {
     "ref": "D17",
     "formula": "D12-D13-D14",
     "role": "calc",
     "style": {
      "numFmt": "$#,##0"
     }
    },
    {
     "ref": "E17",
     "formula": "E12-E13-E14",
     "role": "calc",
     "style": {
      "numFmt": "$#,##0"
     }
    },
    {
     "ref": "F17",
     "formula": "F12-F13-F14",
     "role": "calc",
     "style": {
      "numFmt": "$#,##0"
     }
    },
    {
     "ref": "G17",
     "formula": "G12-G13-G14",
     "role": "calc",
     "style": {
      "numFmt": "$#,##0"
     }
    },
    {
     "ref": "H17",
     "formula": "SUM(B17:G17)",
     "role": "total",
     "style": {
      "numFmt": "$#,##0",
      "bold": true
     }
    }
   ],
   "charts": [
    {
     "type": "column",
     "anchor": "B19",
     "title": "Closing cash grows steadily each month",
     "widthCols": 6,
     "heightRows": 14,
     "categories": "'Cash Plan'!B1:G1",
     "series": [
      {
       "name": "Closing cash",
       "values": "'Cash Plan'!B15:G15",
       "color": "0F766E"
      }
     ],
     "yAxis": {
      "title": "USD",
      "numFmt": "$#,##0"
     },
     "legend": "none"
    }
   ],
   "conditionalFormats": [
    {
     "range": "B15:G15",
     "rule": {
      "type": "cellIs",
      "operator": "lt",
      "value": 0
     },
     "style": {
      "fontColor": "DC2626",
      "bold": true
     }
    }
   ]
  }
 ]
};

/** q-cash-plan: create_workbook */
export const printShopCashPlan: WorkbookSpecInput = {
 "version": 1,
 "title": "Print shop cash plan Jul–Dec 2027",
 "locale": "de-DE",
 "font": {
  "name": "Arial",
  "size": 10
 },
 "styles": [
  {
   "id": "eur",
   "numFmt": "#,##0 \"EUR\"",
   "align": "right"
  },
  {
   "id": "pct",
   "numFmt": "0.0%",
   "align": "right"
  },
  {
   "id": "hdr",
   "bold": true,
   "align": "center",
   "border": "bottom",
   "fill": "1F4E79",
   "fontColor": "FFFFFF"
  },
  {
   "id": "lbl",
   "bold": true
  },
  {
   "id": "tot",
   "bold": true,
   "border": "topBottom",
   "numFmt": "#,##0 \"EUR\"",
   "align": "right"
  },
  {
   "id": "inp",
   "numFmt": "#,##0 \"EUR\"",
   "fill": "FFF2CC",
   "align": "right"
  },
  {
   "id": "inpPct",
   "numFmt": "0.0%",
   "fill": "FFF2CC",
   "align": "right"
  }
 ],
 "sheets": [
  {
   "name": "Cash plan",
   "freeze": {
    "rows": 1,
    "cols": 1
   },
   "columns": [
    {
     "col": "A",
     "width": 28
    },
    {
     "col": "B",
     "width": 16
    },
    {
     "col": "C",
     "width": 16
    },
    {
     "col": "D",
     "width": 16
    },
    {
     "col": "E",
     "width": 16
    },
    {
     "col": "F",
     "width": 16
    },
    {
     "col": "G",
     "width": 16
    }
   ],
   "cells": [
    {
     "ref": "A1",
     "value": "",
     "style": "hdr"
    },
    {
     "ref": "B1",
     "value": "Jul 2027",
     "style": "hdr"
    },
    {
     "ref": "C1",
     "value": "Aug 2027",
     "style": "hdr"
    },
    {
     "ref": "D1",
     "value": "Sep 2027",
     "style": "hdr"
    },
    {
     "ref": "E1",
     "value": "Oct 2027",
     "style": "hdr"
    },
    {
     "ref": "F1",
     "value": "Nov 2027",
     "style": "hdr"
    },
    {
     "ref": "G1",
     "value": "Dec 2027",
     "style": "hdr"
    },
    {
     "ref": "A3",
     "value": "Opening cash",
     "role": "label",
     "style": "lbl"
    },
    {
     "ref": "B3",
     "formula": "=Assumptions!B2",
     "role": "calc",
     "style": "eur"
    },
    {
     "ref": "C3",
     "formula": "=B9",
     "role": "calc",
     "style": "eur"
    },
    {
     "ref": "D3",
     "formula": "=C9",
     "role": "calc",
     "style": "eur"
    },
    {
     "ref": "E3",
     "formula": "=D9",
     "role": "calc",
     "style": "eur"
    },
    {
     "ref": "F3",
     "formula": "=E9",
     "role": "calc",
     "style": "eur"
    },
    {
     "ref": "G3",
     "formula": "=F9",
     "role": "calc",
     "style": "eur"
    },
    {
     "ref": "A4",
     "value": "Revenue",
     "role": "label"
    },
    {
     "ref": "B4",
     "formula": "=Assumptions!B4",
     "role": "calc",
     "style": "eur"
    },
    {
     "ref": "C4",
     "formula": "=B4*(1+Assumptions!B5)",
     "role": "calc",
     "style": "eur"
    },
    {
     "ref": "D4",
     "formula": "=C4*(1+Assumptions!B5)",
     "role": "calc",
     "style": "eur"
    },
    {
     "ref": "E4",
     "formula": "=D4*(1+Assumptions!B5)",
     "role": "calc",
     "style": "eur"
    },
    {
     "ref": "F4",
     "formula": "=E4*(1+Assumptions!B5)",
     "role": "calc",
     "style": "eur"
    },
    {
     "ref": "G4",
     "formula": "=F4*(1+Assumptions!B5)",
     "role": "calc",
     "style": "eur"
    },
    {
     "ref": "A5",
     "value": "Materials",
     "role": "label"
    },
    {
     "ref": "B5",
     "formula": "=-B4*Assumptions!B6",
     "role": "calc",
     "style": "eur"
    },
    {
     "ref": "C5",
     "formula": "=-C4*Assumptions!B6",
     "role": "calc",
     "style": "eur"
    },
    {
     "ref": "D5",
     "formula": "=-D4*Assumptions!B6",
     "role": "calc",
     "style": "eur"
    },
    {
     "ref": "E5",
     "formula": "=-E4*Assumptions!B6",
     "role": "calc",
     "style": "eur"
    },
    {
     "ref": "F5",
     "formula": "=-F4*Assumptions!B6",
     "role": "calc",
     "style": "eur"
    },
    {
     "ref": "G5",
     "formula": "=-G4*Assumptions!B6",
     "role": "calc",
     "style": "eur"
    },
    {
     "ref": "A6",
     "value": "Rent",
     "role": "label"
    },
    {
     "ref": "B6",
     "formula": "=-Assumptions!B7",
     "role": "calc",
     "style": "eur"
    },
    {
     "ref": "C6",
     "formula": "=-Assumptions!B7",
     "role": "calc",
     "style": "eur"
    },
    {
     "ref": "D6",
     "formula": "=-Assumptions!B7",
     "role": "calc",
     "style": "eur"
    },
    {
     "ref": "E6",
     "formula": "=-Assumptions!B7",
     "role": "calc",
     "style": "eur"
    },
    {
     "ref": "F6",
     "formula": "=-Assumptions!B7",
     "role": "calc",
     "style": "eur"
    },
    {
     "ref": "G6",
     "formula": "=-Assumptions!B7",
     "role": "calc",
     "style": "eur"
    },
    {
     "ref": "A7",
     "value": "Salaries",
     "role": "label"
    },
    {
     "ref": "B7",
     "formula": "=-Assumptions!B8",
     "role": "calc",
     "style": "eur"
    },
    {
     "ref": "C7",
     "formula": "=-Assumptions!B8",
     "role": "calc",
     "style": "eur"
    },
    {
     "ref": "D7",
     "formula": "=-Assumptions!B8",
     "role": "calc",
     "style": "eur"
    },
    {
     "ref": "E7",
     "formula": "=-Assumptions!B8",
     "role": "calc",
     "style": "eur"
    },
    {
     "ref": "F7",
     "formula": "=-Assumptions!B8",
     "role": "calc",
     "style": "eur"
    },
    {
     "ref": "G7",
     "formula": "=-Assumptions!B8",
     "role": "calc",
     "style": "eur"
    },
    {
     "ref": "A8",
     "value": "Net cash flow",
     "role": "label",
     "style": "lbl"
    },
    {
     "ref": "B8",
     "formula": "=SUM(B4:B7)",
     "role": "calc",
     "style": "tot"
    },
    {
     "ref": "C8",
     "formula": "=SUM(C4:C7)",
     "role": "calc",
     "style": "tot"
    },
    {
     "ref": "D8",
     "formula": "=SUM(D4:D7)",
     "role": "calc",
     "style": "tot"
    },
    {
     "ref": "E8",
     "formula": "=SUM(E4:E7)",
     "role": "calc",
     "style": "tot"
    },
    {
     "ref": "F8",
     "formula": "=SUM(F4:F7)",
     "role": "calc",
     "style": "tot"
    },
    {
     "ref": "G8",
     "formula": "=SUM(G4:G7)",
     "role": "calc",
     "style": "tot"
    },
    {
     "ref": "A9",
     "value": "Closing cash",
     "role": "label",
     "style": "lbl"
    },
    {
     "ref": "B9",
     "formula": "=B3+B8",
     "role": "calc",
     "style": "tot"
    },
    {
     "ref": "C9",
     "formula": "=C3+C8",
     "role": "calc",
     "style": "tot"
    },
    {
     "ref": "D9",
     "formula": "=D3+D8",
     "role": "calc",
     "style": "tot"
    },
    {
     "ref": "E9",
     "formula": "=E3+E8",
     "role": "calc",
     "style": "tot"
    },
    {
     "ref": "F9",
     "formula": "=F3+F8",
     "role": "calc",
     "style": "tot"
    },
    {
     "ref": "G9",
     "formula": "=G3+G8",
     "role": "calc",
     "style": "tot"
    }
   ],
   "charts": [
    {
     "type": "column",
     "anchor": "A11",
     "title": "Closing cash stays above 35 000 EUR every month",
     "widthCols": 7,
     "heightRows": 15,
     "categories": "'Cash plan'!B1:G1",
     "series": [
      {
       "name": "Closing cash",
       "values": "'Cash plan'!B9:G9",
       "color": "1F4E79"
      }
     ],
     "yAxis": {
      "title": "EUR",
      "numFmt": "#,##0"
     }
    }
   ]
  },
  {
   "name": "Assumptions",
   "columns": [
    {
     "col": "A",
     "width": 32
    },
    {
     "col": "B",
     "width": 18
    }
   ],
   "cells": [
    {
     "ref": "A1",
     "value": "Assumptions",
     "style": "lbl"
    },
    {
     "ref": "A2",
     "value": "Opening cash (EUR)",
     "role": "label"
    },
    {
     "ref": "B2",
     "value": 35000,
     "role": "input",
     "style": "inp"
    },
    {
     "ref": "A4",
     "value": "Revenue Jul 2027 (EUR)",
     "role": "label"
    },
    {
     "ref": "B4",
     "value": 22000,
     "role": "input",
     "style": "inp"
    },
    {
     "ref": "A5",
     "value": "Monthly revenue growth",
     "role": "label"
    },
    {
     "ref": "B5",
     "value": 0.02,
     "role": "input",
     "style": "inpPct"
    },
    {
     "ref": "A6",
     "value": "Materials (% of revenue)",
     "role": "label"
    },
    {
     "ref": "B6",
     "value": 0.4,
     "role": "input",
     "style": "inpPct"
    },
    {
     "ref": "A7",
     "value": "Monthly rent (EUR)",
     "role": "label"
    },
    {
     "ref": "B7",
     "value": 3500,
     "role": "input",
     "style": "inp"
    },
    {
     "ref": "A8",
     "value": "Monthly salaries (EUR)",
     "role": "label"
    },
    {
     "ref": "B8",
     "value": 9000,
     "role": "input",
     "style": "inp"
    }
   ]
  }
 ]
};

/** budget-vs-actual: create_workbook */
export const budgetVsActual: WorkbookSpecInput = {
 "version": 1,
 "title": "Q3 2026 Operating costs vs budget",
 "locale": "en-US",
 "styles": [
  {
   "id": "pct",
   "numFmt": "0.0%",
   "align": "right"
  },
  {
   "id": "usd",
   "numFmt": "#,##0",
   "align": "right"
  },
  {
   "id": "input-usd",
   "numFmt": "#,##0",
   "align": "right"
  },
  {
   "id": "input-pct",
   "numFmt": "0.0%",
   "align": "right"
  },
  {
   "id": "flag",
   "align": "center",
   "bold": true
  }
 ],
 "names": [
  {
   "name": "VarianceThreshold",
   "ref": "Summary!$C$2",
   "comment": "Flag lines where absolute variance % exceeds this value"
  }
 ],
 "sheets": [
  {
   "name": "Summary",
   "freeze": {
    "rows": 5,
    "cols": 1
   },
   "columns": [
    {
     "col": "A",
     "width": 28
    },
    {
     "col": "B",
     "width": 16
    },
    {
     "col": "C",
     "width": 16
    },
    {
     "col": "D",
     "width": 18
    },
    {
     "col": "E",
     "width": 16
    },
    {
     "col": "F",
     "width": 14
    }
   ],
   "cells": [
    {
     "ref": "A1",
     "value": "Q3 2026 Operating costs vs budget",
     "role": "header",
     "style": {
      "bold": true,
      "fontSize": 14
     }
    },
    {
     "ref": "A2",
     "value": "Variance threshold",
     "role": "label"
    },
    {
     "ref": "C2",
     "value": 0.05,
     "role": "input",
     "style": "input-pct",
     "note": "Change this value to adjust the flag trigger. Any line whose absolute variance % exceeds this threshold will be flagged."
    },
    {
     "ref": "A4",
     "value": "",
     "role": "header"
    },
    {
     "ref": "A5",
     "value": "Cost line",
     "role": "header",
     "style": {
      "bold": true,
      "border": "bottom"
     }
    },
    {
     "ref": "B5",
     "value": "Budget (USD)",
     "role": "header",
     "style": {
      "bold": true,
      "border": "bottom",
      "align": "right"
     }
    },
    {
     "ref": "C5",
     "value": "Actual (USD)",
     "role": "header",
     "style": {
      "bold": true,
      "border": "bottom",
      "align": "right"
     }
    },
    {
     "ref": "D5",
     "value": "Variance (USD)",
     "role": "header",
     "style": {
      "bold": true,
      "border": "bottom",
      "align": "right"
     }
    },
    {
     "ref": "E5",
     "value": "Variance %",
     "role": "header",
     "style": {
      "bold": true,
      "border": "bottom",
      "align": "right"
     }
    },
    {
     "ref": "F5",
     "value": "Flag",
     "role": "header",
     "style": {
      "bold": true,
      "border": "bottom",
      "align": "center"
     }
    },
    {
     "ref": "A6",
     "value": "Salaries & wages",
     "role": "label"
    },
    {
     "ref": "B6",
     "value": null,
     "role": "input",
     "style": "input-usd",
     "note": "Enter Q3 budget amount"
    },
    {
     "ref": "C6",
     "value": null,
     "role": "input",
     "style": "input-usd",
     "note": "Enter Q3 actual amount"
    },
    {
     "ref": "D6",
     "formula": "=C6-B6",
     "role": "calc",
     "style": "usd"
    },
    {
     "ref": "E6",
     "formula": "=IF(B6=0,0,(C6-B6)/B6)",
     "role": "calc",
     "style": "pct"
    },
    {
     "ref": "F6",
     "formula": "=IF(ABS(E6)>VarianceThreshold,\"!!\",\"\")",
     "role": "calc",
     "style": "flag"
    },
    {
     "ref": "A7",
     "value": "Rent & facilities",
     "role": "label"
    },
    {
     "ref": "B7",
     "value": null,
     "role": "input",
     "style": "input-usd",
     "note": "Enter Q3 budget amount"
    },
    {
     "ref": "C7",
     "value": null,
     "role": "input",
     "style": "input-usd",
     "note": "Enter Q3 actual amount"
    },
    {
     "ref": "D7",
     "formula": "=C7-B7",
     "role": "calc",
     "style": "usd"
    },
    {
     "ref": "E7",
     "formula": "=IF(B7=0,0,(C7-B7)/B7)",
     "role": "calc",
     "style": "pct"
    },
    {
     "ref": "F7",
     "formula": "=IF(ABS(E7)>VarianceThreshold,\"!!\",\"\")",
     "role": "calc",
     "style": "flag"
    },
    {
     "ref": "A8",
     "value": "Utilities",
     "role": "label"
    },
    {
     "ref": "B8",
     "value": null,
     "role": "input",
     "style": "input-usd",
     "note": "Enter Q3 budget amount"
    },
    {
     "ref": "C8",
     "value": null,
     "role": "input",
     "style": "input-usd",
     "note": "Enter Q3 actual amount"
    },
    {
     "ref": "D8",
     "formula": "=C8-B8",
     "role": "calc",
     "style": "usd"
    },
    {
     "ref": "E8",
     "formula": "=IF(B8=0,0,(C8-B8)/B8)",
     "role": "calc",
     "style": "pct"
    },
    {
     "ref": "F8",
     "formula": "=IF(ABS(E8)>VarianceThreshold,\"!!\",\"\")",
     "role": "calc",
     "style": "flag"
    },
    {
     "ref": "A9",
     "value": "Insurance",
     "role": "label"
    },
    {
     "ref": "B9",
     "value": null,
     "role": "input",
     "style": "input-usd",
     "note": "Enter Q3 budget amount"
    },
    {
     "ref": "C9",
     "value": null,
     "role": "input",
     "style": "input-usd",
     "note": "Enter Q3 actual amount"
    },
    {
     "ref": "D9",
     "formula": "=C9-B9",
     "role": "calc",
     "style": "usd"
    },
    {
     "ref": "E9",
     "formula": "=IF(B9=0,0,(C9-B9)/B9)",
     "role": "calc",
     "style": "pct"
    },
    {
     "ref": "F9",
     "formula": "=IF(ABS(E9)>VarianceThreshold,\"!!\",\"\")",
     "role": "calc",
     "style": "flag"
    },
    {
     "ref": "A10",
     "value": "Travel & entertainment",
     "role": "label"
    },
    {
     "ref": "B10",
     "value": null,
     "role": "input",
     "style": "input-usd",
     "note": "Enter Q3 budget amount"
    },
    {
     "ref": "C10",
     "value": null,
     "role": "input",
     "style": "input-usd",
     "note": "Enter Q3 actual amount"
    },
    {
     "ref": "D10",
     "formula": "=C10-B10",
     "role": "calc",
     "style": "usd"
    },
    {
     "ref": "E10",
     "formula": "=IF(B10=0,0,(C10-B10)/B10)",
     "role": "calc",
     "style": "pct"
    },
    {
     "ref": "F10",
     "formula": "=IF(ABS(E10)>VarianceThreshold,\"!!\",\"\")",
     "role": "calc",
     "style": "flag"
    },
    {
     "ref": "A11",
     "value": "Professional services",
     "role": "label"
    },
    {
     "ref": "B11",
     "value": null,
     "role": "input",
     "style": "input-usd",
     "note": "Enter Q3 budget amount"
    },
    {
     "ref": "C11",
     "value": null,
     "role": "input",
     "style": "input-usd",
     "note": "Enter Q3 actual amount"
    },
    {
     "ref": "D11",
     "formula": "=C11-B11",
     "role": "calc",
     "style": "usd"
    },
    {
     "ref": "E11",
     "formula": "=IF(B11=0,0,(C11-B11)/B11)",
     "role": "calc",
     "style": "pct"
    },
    {
     "ref": "F11",
     "formula": "=IF(ABS(E11)>VarianceThreshold,\"!!\",\"\")",
     "role": "calc",
     "style": "flag"
    },
    {
     "ref": "A12",
     "value": "IT & software",
     "role": "label"
    },
    {
     "ref": "B12",
     "value": null,
     "role": "input",
     "style": "input-usd",
     "note": "Enter Q3 budget amount"
    },
    {
     "ref": "C12",
     "value": null,
     "role": "input",
     "style": "input-usd",
     "note": "Enter Q3 actual amount"
    },
    {
     "ref": "D12",
     "formula": "=C12-B12",
     "role": "calc",
     "style": "usd"
    },
    {
     "ref": "E12",
     "formula": "=IF(B12=0,0,(C12-B12)/B12)",
     "role": "calc",
     "style": "pct"
    },
    {
     "ref": "F12",
     "formula": "=IF(ABS(E12)>VarianceThreshold,\"!!\",\"\")",
     "role": "calc",
     "style": "flag"
    },
    {
     "ref": "A13",
     "value": "Total",
     "role": "total",
     "style": {
      "bold": true,
      "border": "topBottom"
     }
    },
    {
     "ref": "B13",
     "formula": "=SUM(B6:B12)",
     "role": "total",
     "style": {
      "bold": true,
      "border": "topBottom",
      "numFmt": "#,##0",
      "align": "right"
     }
    },
    {
     "ref": "C13",
     "formula": "=SUM(C6:C12)",
     "role": "total",
     "style": {
      "bold": true,
      "border": "topBottom",
      "numFmt": "#,##0",
      "align": "right"
     }
    },
    {
     "ref": "D13",
     "formula": "=SUM(D6:D12)",
     "role": "total",
     "style": {
      "bold": true,
      "border": "topBottom",
      "numFmt": "#,##0",
      "align": "right"
     }
    },
    {
     "ref": "E13",
     "formula": "=IF(B13=0,0,(C13-B13)/B13)",
     "role": "total",
     "style": {
      "bold": true,
      "border": "topBottom",
      "numFmt": "0.0%",
      "align": "right"
     }
    },
    {
     "ref": "F13",
     "formula": "=IF(ABS(E13)>VarianceThreshold,\"!!\",\"\")",
     "role": "total",
     "style": {
      "bold": true,
      "border": "topBottom",
      "align": "center"
     }
    }
   ],
   "conditionalFormats": [
    {
     "range": "F6:F13",
     "rule": {
      "type": "formula",
      "formula": "=F6=\"!!\""
     },
     "style": {
      "fontColor": "CC0000",
      "bold": true
     }
    },
    {
     "range": "D6:D12",
     "rule": {
      "type": "cellIs",
      "operator": "gt",
      "value": 0
     },
     "style": {
      "fontColor": "CC0000"
     }
    },
    {
     "range": "D6:D12",
     "rule": {
      "type": "cellIs",
      "operator": "lt",
      "value": 0
     },
     "style": {
      "fontColor": "007A33"
     }
    }
   ],
   "charts": [
    {
     "type": "bar",
     "anchor": "A15",
     "title": "Budget vs actual by cost line",
     "widthCols": 6,
     "heightRows": 14,
     "categories": "Summary!$A$6:$A$12",
     "series": [
      {
       "name": "Budget",
       "values": "Summary!$B$6:$B$12",
       "color": "4472C4"
      },
      {
       "name": "Actual",
       "values": "Summary!$C$6:$C$12",
       "color": "ED7D31"
      }
     ],
     "legend": "bottom",
     "yAxis": {
      "numFmt": "#,##0",
      "title": "USD"
     }
    }
   ]
  }
 ]
};

/** q-budget-actual: create_workbook */
export const studioBudgetActual: WorkbookSpecInput = {
 "version": 1,
 "title": "Design studio – Budget vs actual, October 2027",
 "locale": "de-DE",
 "font": {
  "name": "Arial",
  "size": 11
 },
 "names": [
  {
   "name": "Threshold",
   "ref": "'Budget vs actual'!$B$10",
   "comment": "Variance % above which a line is flagged OVER"
  }
 ],
 "styles": [
  {
   "id": "eur",
   "numFmt": "#,##0 \"EUR\"",
   "align": "right"
  },
  {
   "id": "pct",
   "numFmt": "0.0%",
   "align": "right"
  },
  {
   "id": "flag",
   "align": "center"
  },
  {
   "id": "hdr",
   "bold": true,
   "border": "bottom",
   "align": "center"
  },
  {
   "id": "hdr-l",
   "bold": true,
   "border": "bottom",
   "align": "left"
  },
  {
   "id": "tot",
   "bold": true,
   "border": "topBottom",
   "numFmt": "#,##0 \"EUR\"",
   "align": "right"
  },
  {
   "id": "tot-pct",
   "bold": true,
   "border": "topBottom",
   "numFmt": "0.0%",
   "align": "right"
  },
  {
   "id": "tot-flag",
   "bold": true,
   "border": "topBottom",
   "align": "center"
  },
  {
   "id": "tot-lbl",
   "bold": true,
   "border": "topBottom",
   "align": "left"
  },
  {
   "id": "input-pct",
   "numFmt": "0%",
   "align": "right"
  }
 ],
 "sheets": [
  {
   "name": "Budget vs actual",
   "freeze": {
    "rows": 2,
    "cols": 0
   },
   "columns": [
    {
     "col": "A",
     "width": 22
    },
    {
     "col": "B",
     "width": 16
    },
    {
     "col": "C",
     "width": 16
    },
    {
     "col": "D",
     "width": 16
    },
    {
     "col": "E",
     "width": 14
    },
    {
     "col": "F",
     "width": 14
    }
   ],
   "cells": [
    {
     "ref": "A1",
     "value": "Design studio – Budget vs actual, October 2027",
     "style": {
      "bold": true,
      "fontSize": 13
     }
    },
    {
     "ref": "A2",
     "value": "Category",
     "role": "header",
     "style": "hdr-l"
    },
    {
     "ref": "B2",
     "value": "Budget (EUR)",
     "role": "header",
     "style": "hdr"
    },
    {
     "ref": "C2",
     "value": "Actual (EUR)",
     "role": "header",
     "style": "hdr"
    },
    {
     "ref": "D2",
     "value": "Variance (EUR)",
     "role": "header",
     "style": "hdr"
    },
    {
     "ref": "E2",
     "value": "Variance %",
     "role": "header",
     "style": "hdr"
    },
    {
     "ref": "F2",
     "value": "Flag",
     "role": "header",
     "style": "hdr"
    },
    {
     "ref": "A3",
     "value": "Salaries",
     "role": "label"
    },
    {
     "ref": "B3",
     "value": 42000,
     "role": "input",
     "style": "eur"
    },
    {
     "ref": "C3",
     "value": 43500,
     "role": "input",
     "style": "eur"
    },
    {
     "ref": "D3",
     "formula": "=C3-B3",
     "role": "calc",
     "style": "eur"
    },
    {
     "ref": "E3",
     "formula": "=IF(B3=0,0,D3/B3)",
     "role": "calc",
     "style": "pct"
    },
    {
     "ref": "F3",
     "formula": "=IF(E3>Threshold,\"OVER\",\"\")",
     "role": "calc",
     "style": "flag"
    },
    {
     "ref": "A4",
     "value": "Software",
     "role": "label"
    },
    {
     "ref": "B4",
     "value": 3000,
     "role": "input",
     "style": "eur"
    },
    {
     "ref": "C4",
     "value": 2400,
     "role": "input",
     "style": "eur"
    },
    {
     "ref": "D4",
     "formula": "=C4-B4",
     "role": "calc",
     "style": "eur"
    },
    {
     "ref": "E4",
     "formula": "=IF(B4=0,0,D4/B4)",
     "role": "calc",
     "style": "pct"
    },
    {
     "ref": "F4",
     "formula": "=IF(E4>Threshold,\"OVER\",\"\")",
     "role": "calc",
     "style": "flag"
    },
    {
     "ref": "A5",
     "value": "Travel",
     "role": "label"
    },
    {
     "ref": "B5",
     "value": 2500,
     "role": "input",
     "style": "eur"
    },
    {
     "ref": "C5",
     "value": 3900,
     "role": "input",
     "style": "eur"
    },
    {
     "ref": "D5",
     "formula": "=C5-B5",
     "role": "calc",
     "style": "eur"
    },
    {
     "ref": "E5",
     "formula": "=IF(B5=0,0,D5/B5)",
     "role": "calc",
     "style": "pct"
    },
    {
     "ref": "F5",
     "formula": "=IF(E5>Threshold,\"OVER\",\"\")",
     "role": "calc",
     "style": "flag"
    },
    {
     "ref": "A6",
     "value": "Office",
     "role": "label"
    },
    {
     "ref": "B6",
     "value": 6000,
     "role": "input",
     "style": "eur"
    },
    {
     "ref": "C6",
     "value": 6000,
     "role": "input",
     "style": "eur"
    },
    {
     "ref": "D6",
     "formula": "=C6-B6",
     "role": "calc",
     "style": "eur"
    },
    {
     "ref": "E6",
     "formula": "=IF(B6=0,0,D6/B6)",
     "role": "calc",
     "style": "pct"
    },
    {
     "ref": "F6",
     "formula": "=IF(E6>Threshold,\"OVER\",\"\")",
     "role": "calc",
     "style": "flag"
    },
    {
     "ref": "A8",
     "value": "Total",
     "role": "total",
     "style": "tot-lbl"
    },
    {
     "ref": "B8",
     "formula": "=SUM(B3:B6)",
     "role": "total",
     "style": "tot"
    },
    {
     "ref": "C8",
     "formula": "=SUM(C3:C6)",
     "role": "total",
     "style": "tot"
    },
    {
     "ref": "D8",
     "formula": "=C8-B8",
     "role": "total",
     "style": "tot"
    },
    {
     "ref": "E8",
     "formula": "=IF(B8=0,0,D8/B8)",
     "role": "total",
     "style": "tot-pct"
    },
    {
     "ref": "F8",
     "formula": "=IF(E8>Threshold,\"OVER\",\"\")",
     "role": "total",
     "style": "tot-flag"
    },
    {
     "ref": "A10",
     "value": "Flag threshold",
     "role": "label"
    },
    {
     "ref": "B10",
     "value": 0.1,
     "role": "input",
     "style": "input-pct",
     "note": "Lines with variance % above this value are flagged OVER. Change to adjust sensitivity."
    }
   ],
   "conditionalFormats": [
    {
     "range": "F3:F6",
     "rule": {
      "type": "cellIs",
      "operator": "eq",
      "value": "OVER"
     },
     "style": {
      "fontColor": "FFFFFF",
      "fill": "DC2626",
      "bold": true
     }
    },
    {
     "range": "F8",
     "rule": {
      "type": "cellIs",
      "operator": "eq",
      "value": "OVER"
     },
     "style": {
      "fontColor": "FFFFFF",
      "fill": "DC2626",
      "bold": true
     }
    },
    {
     "range": "D3:D6",
     "rule": {
      "type": "cellIs",
      "operator": "gt",
      "value": 0
     },
     "style": {
      "fontColor": "DC2626"
     }
    },
    {
     "range": "D3:D6",
     "rule": {
      "type": "cellIs",
      "operator": "lt",
      "value": 0
     },
     "style": {
      "fontColor": "16A34A"
     }
    }
   ],
   "charts": [
    {
     "type": "column",
     "anchor": "A12",
     "title": "October 2027 – Budget vs actual by category",
     "widthCols": 6,
     "heightRows": 14,
     "categories": "'Budget vs actual'!A3:A6",
     "series": [
      {
       "name": "Budget",
       "values": "'Budget vs actual'!B3:B6",
       "color": "3B82F6"
      },
      {
       "name": "Actual",
       "values": "'Budget vs actual'!C3:C6",
       "color": "F97316"
      }
     ],
     "legend": "bottom",
     "yAxis": {
      "title": "EUR",
      "numFmt": "#,##0"
     }
    }
   ]
  }
 ]
};

/** expense-policy: create_document */
export const expensePolicy: DocumentSpecInput = {
 "title": "Expense policy",
 "lang": "en-US",
 "blocks": [
  {
   "kind": "heading",
   "level": 1,
   "text": "Expense policy"
  },
  {
   "kind": "paragraph",
   "text": "This policy applies to all employees. It explains what the company reimburses, the limits that apply, and how to submit a claim. Spend company money the way you would spend your own: get value, keep receipts, and stay within the limits below."
  },
  {
   "kind": "heading",
   "level": 2,
   "text": "Rules"
  },
  {
   "kind": "list",
   "style": "number",
   "items": [
    "Every expense must have a clear business purpose. If you would not explain it to a colleague, do not claim it.",
    "Get your manager's approval before spending more than $250 in a single transaction.",
    "Keep the original receipt for every purchase. A photo or scan is acceptable as long as the date, vendor, amount and items are legible.",
    "Submit claims within 30 calendar days of the expense. Late claims may be refused.",
    "Use the company credit card for travel and accommodation when one has been issued to you. Personal cards are only for small or unexpected costs.",
    "Choose the most cost-effective option that meets the business need. Book economy class for flights under five hours.",
    "Alcohol is not reimbursable, even during client entertainment.",
    "Expenses that fall outside this policy need written approval from a director before the money is spent."
   ]
  },
  {
   "kind": "heading",
   "level": 2,
   "text": "Spending limits"
  },
  {
   "kind": "paragraph",
   "text": "The table below shows the maximum amount per person, per occasion, unless a director approves a higher amount in writing."
  },
  {
   "kind": "table",
   "columns": [
    "Category",
    "Limit",
    "Notes"
   ],
   "rows": [
    [
     "Meals (solo, while traveling)",
     "$40 per meal",
     "Breakfast, lunch or dinner"
    ],
    [
     "Meals (client entertainment)",
     "$80 per person",
     "Manager approval required"
    ],
    [
     "Team meals and events",
     "$60 per person",
     "Director approval for groups over 10"
    ],
    [
     "Hotels",
     "$200 per night",
     "Domestic travel; actual cost for high-cost cities with prior approval"
    ],
    [
     "Flights (domestic)",
     "Economy class",
     "Book at least 7 days in advance when possible"
    ],
    [
     "Flights (international)",
     "Economy class",
     "Director approval required"
    ],
    [
     "Ground transport (taxi, rideshare)",
     "Actual cost",
     "Use public transport where practical"
    ],
    [
     "Office supplies",
     "$50 per item",
     "Manager approval above $50"
    ],
    [
     "Professional development (books, courses)",
     "$500 per year",
     "Manager approval required"
    ],
    [
     "Home-office equipment",
     "$300 one-time",
     "New employees only; manager approval"
    ]
   ]
  },
  {
   "kind": "heading",
   "level": 2,
   "text": "How to claim"
  },
  {
   "kind": "list",
   "style": "number",
   "items": [
    "Collect your receipts during the trip or event.",
    "Open the expense report form (available on the company intranet or from Finance).",
    "Enter each expense with the date, amount, category from the table above, and a short description of the business purpose.",
    "Attach a photo or scan of every receipt.",
    "Submit the report to your manager for approval.",
    "Once approved, Finance will process reimbursement within 14 business days to your payroll account."
   ]
  },
  {
   "kind": "heading",
   "level": 2,
   "text": "What the company does not pay"
  },
  {
   "kind": "paragraph",
   "text": "The following costs are personal and will not be reimbursed:"
  },
  {
   "kind": "list",
   "style": "bullet",
   "items": [
    "Alcohol and tobacco",
    "Personal travel, entertainment or sightseeing added to a business trip",
    "Fines, penalties or parking tickets",
    "Clothing, unless it is branded safety or uniform wear required for the job",
    "Gym memberships, spa treatments or personal care",
    "Gifts to colleagues (use the company gift program instead)",
    "Upgrades to business or first class without director approval",
    "Any expense without a receipt or submitted more than 30 days late"
   ]
  },
  {
   "kind": "heading",
   "level": 2,
   "text": "Questions"
  },
  {
   "kind": "paragraph",
   "text": "If you are unsure whether a cost is covered, ask your manager or email Finance before you spend. It is easier to get approval in advance than to dispute a rejected claim."
  }
 ],
 "version": 1,
 "page": {}
};

/** meeting-minutes: create_document */
export const meetingMinutes: DocumentSpecInput = {
 "version": 1,
 "title": "Management meeting minutes",
 "lang": "en-GB",
 "page": {
  "size": "A4",
  "orientation": "portrait"
 },
 "header": "Confidential",
 "footer": "Management meeting minutes",
 "blocks": [
  {
   "kind": "heading",
   "level": 1,
   "text": "Management meeting minutes"
  },
  {
   "kind": "table",
   "columns": [
    "Detail",
    "Information"
   ],
   "rows": [
    [
     "Date",
     "17 June 2025"
    ],
    [
     "Time",
     "09:00 – 10:30 (90 minutes)"
    ],
    [
     "Location",
     "Boardroom, 4th Floor"
    ],
    [
     "Chair",
     "Sarah Mitchell, Managing Director"
    ],
    [
     "Minutes taken by",
     "James Hargreaves, Operations Manager"
    ]
   ]
  },
  {
   "kind": "heading",
   "level": 2,
   "text": "Attendees"
  },
  {
   "kind": "list",
   "style": "bullet",
   "items": [
    "Sarah Mitchell – Managing Director (Chair)",
    "David Clarke – Finance Director",
    "Priya Sharma – Head of Product",
    "James Hargreaves – Operations Manager",
    "Laura Bennett – Marketing Director",
    "Tom Okafor – Head of Technology"
   ]
  },
  {
   "kind": "paragraph",
   "text": [
    {
     "text": "Apologies: ",
     "bold": true
    },
    {
     "text": "Rachel Underwood – HR Director (on annual leave)."
    }
   ]
  },
  {
   "kind": "heading",
   "level": 2,
   "text": "Agenda and decisions"
  },
  {
   "kind": "heading",
   "level": 3,
   "text": "1. Q2 financial performance review"
  },
  {
   "kind": "paragraph",
   "text": "David Clarke presented the Q2 management accounts. Revenue was 8% above forecast, driven by stronger-than-expected demand in the enterprise segment. Operating costs were broadly in line with budget, although contractor spend in the technology team was 12% over plan."
  },
  {
   "kind": "paragraph",
   "text": [
    {
     "text": "Decision: ",
     "bold": true
    },
    {
     "text": "The board approved the Q2 accounts for submission to the audit committee. David will prepare a revised full-year forecast reflecting the improved revenue outlook and present it at the July meeting."
    }
   ]
  },
  {
   "kind": "heading",
   "level": 3,
   "text": "2. Product roadmap priorities for H2"
  },
  {
   "kind": "paragraph",
   "text": "Priya Sharma outlined three candidate initiatives for the second half of the year: a self-service customer portal, an expansion of the API platform, and a mobile application refresh. After discussion, the group agreed that the customer portal offered the strongest return on investment and aligned most closely with client feedback."
  },
  {
   "kind": "paragraph",
   "text": [
    {
     "text": "Decision: ",
     "bold": true
    },
    {
     "text": "The customer portal will be prioritised as the lead initiative for H2. Priya and Tom will produce a detailed delivery plan and resource estimate by 1 July, with a formal kick-off targeted for mid-July."
    }
   ]
  },
  {
   "kind": "heading",
   "level": 3,
   "text": "3. Office lease renewal"
  },
  {
   "kind": "paragraph",
   "text": "James Hargreaves reported that the current office lease expires on 30 September. The landlord has offered a three-year renewal at an 8% rent increase. James noted that comparable space in the area is priced 5–10% higher. Laura raised the option of moving to a smaller footprint given the increase in hybrid working since 2023."
  },
  {
   "kind": "paragraph",
   "text": [
    {
     "text": "Decision: ",
     "bold": true
    },
    {
     "text": "James will negotiate with the landlord to cap the increase at 5% and to include a break clause at 18 months. If terms cannot be agreed by 15 July, the team will begin a formal search for alternative premises."
    }
   ]
  },
  {
   "kind": "heading",
   "level": 2,
   "text": "Actions"
  },
  {
   "kind": "table",
   "columns": [
    "Ref",
    "Action",
    "Owner",
    "Due date"
   ],
   "align": [
    "center",
    "left",
    "left",
    "center"
   ],
   "rows": [
    [
     "A1",
     "Prepare revised full-year forecast and circulate to the board",
     "David Clarke",
     "8 Jul 2025"
    ],
    [
     "A2",
     "Produce customer portal delivery plan and resource estimate",
     "Priya Sharma / Tom Okafor",
     "1 Jul 2025"
    ],
    [
     "A3",
     "Negotiate revised lease terms with landlord",
     "James Hargreaves",
     "15 Jul 2025"
    ],
    [
     "A4",
     "Circulate approved Q2 accounts to audit committee",
     "David Clarke",
     "24 Jun 2025"
    ],
    [
     "A5",
     "Share draft customer portal wireframes with Marketing for feedback",
     "Priya Sharma",
     "4 Jul 2025"
    ]
   ]
  },
  {
   "kind": "heading",
   "level": 2,
   "text": "Next meeting"
  },
  {
   "kind": "paragraph",
   "text": "Tuesday 15 July 2025, 09:00 – 10:30, Boardroom."
  },
  {
   "kind": "paragraph",
   "text": [
    {
     "text": "Minutes approved by: ",
     "bold": true
    },
    {
     "text": "Sarah Mitchell, Managing Director"
    }
   ]
  }
 ]
};

/** board-update: create_deck */
export const boardUpdate: DeckSpecInput = {
 "title": "Board report - October results and Plant 2 update",
 "author": "Management team",
 "footer": "Confidential - board use only",
 "slideNumbers": true,
 "theme": {
  "headFont": "Arial",
  "bodyFont": "Arial",
  "colors": {
   "accent": "2D6A4F",
   "accent2": "D4A030",
   "ink": "1F2937",
   "muted": "6B7280",
   "paper": "FFFFFF"
  }
 },
 "slides": [
  {
   "kind": "title",
   "title": "Board report: year-to-date results and Plant 2 progress",
   "subtitle": "For the ten months ended 31 October 2024",
   "notes": "Welcome the board. This pack covers four topics: financial performance to end-October against plan, the timeline for Plant 2, principal risks, and one decision we need from the board today."
  },
  {
   "kind": "section",
   "title": "Financial performance",
   "subtitle": "Year-to-date results to 31 October against plan"
  },
  {
   "kind": "stat",
   "title": "Revenue is ahead of plan while margins held steady",
   "stats": [
    {
     "value": "£48.2m",
     "caption": "YTD revenue (plan £46.0m)"
    },
    {
     "value": "+4.8%",
     "caption": "Ahead of plan"
    },
    {
     "value": "31.4%",
     "caption": "Gross margin (plan 31.0%)"
    },
    {
     "value": "£3.1m",
     "caption": "EBITDA (plan £2.8m)"
    }
   ],
   "notes": "Revenue beat plan by £2.2m, driven mainly by volume gains in retail-ready meals. Gross margin benefited from lower wheat costs in Q3. EBITDA is £0.3m ahead of plan, after absorbing £0.4m of unplanned Plant 2 pre-opening costs."
  },
  {
   "kind": "chart",
   "title": "Monthly revenue has tracked above plan since June",
   "chart": {
    "type": "column",
    "categories": [
     "Jan",
     "Feb",
     "Mar",
     "Apr",
     "May",
     "Jun",
     "Jul",
     "Aug",
     "Sep",
     "Oct"
    ],
    "series": [
     {
      "name": "Actual",
      "values": [
       4.2,
       4.3,
       4.5,
       4.6,
       4.7,
       5,
       5.1,
       5.2,
       5.3,
       5.3
      ]
     },
     {
      "name": "Plan",
      "values": [
       4.3,
       4.3,
       4.5,
       4.5,
       4.6,
       4.7,
       4.7,
       4.8,
       4.8,
       4.8
      ]
     }
    ],
    "unit": "£ millions",
    "numFmt": "#,##0.0",
    "showValues": false
   },
   "takeaway": "Revenue overtook plan in June and the gap has widened each month since.",
   "notes": "August and September included seasonal uplift from back-to-school meal kits. October held at £5.3m, our strongest month this year."
  },
  {
   "kind": "table",
   "title": "Cost lines are broadly on plan except raw materials",
   "columns": [
    "£m",
    "YTD actual",
    "YTD plan",
    "Variance"
   ],
   "rows": [
    [
     "Raw materials",
     21.5,
     21.8,
     0.3
    ],
    [
     "Direct labour",
     8.4,
     8.3,
     -0.1
    ],
    [
     "Packaging",
     3.9,
     3.8,
     -0.1
    ],
    [
     "Logistics",
     4.1,
     4,
     -0.1
    ],
    [
     "Overheads",
     7.2,
     7.3,
     0.1
    ],
    [
     "Total costs",
     45.1,
     45.2,
     0.1
    ]
   ],
   "highlightLastRow": true,
   "align": [
    "left",
    "right",
    "right",
    "right"
   ],
   "notes": "Raw-material savings reflect the wheat price drop in Q3. Labour and packaging are slightly over plan due to extra shifts to meet higher volumes. Net cost variance is £0.1m favourable."
  },
  {
   "kind": "section",
   "title": "Plant 2 progress",
   "subtitle": "Timeline to first production at the new facility"
  },
  {
   "kind": "timeline",
   "title": "Plant 2 is on track for first production in June 2025",
   "steps": [
    {
     "label": "Jul 2024",
     "title": "Building works completed",
     "body": "Shell and core handed over on schedule"
    },
    {
     "label": "Nov 2024",
     "title": "Line installation begins",
     "body": "Two chilled-meal lines shipped from supplier"
    },
    {
     "label": "Jan 2025",
     "title": "Utilities commissioning",
     "body": "Power, water, refrigeration tested"
    },
    {
     "label": "Mar 2025",
     "title": "Trial production runs",
     "body": "Three-week validation with retail customers"
    },
    {
     "label": "May 2025",
     "title": "BRC audit",
     "body": "Food-safety certification required before shipping"
    },
    {
     "label": "Jun 2025",
     "title": "First commercial production",
     "body": "Initial capacity: 120k meals per week"
    }
   ],
   "notes": "Capital spend to date is £11.2m of a £14.5m budget. Remaining spend falls in Q1 and Q2 2025. The critical path runs through line installation and BRC audit. Any delay to line installation beyond mid-December puts the June target at risk."
  },
  {
   "kind": "section",
   "title": "Principal risks",
   "subtitle": "Top risks and mitigating actions"
  },
  {
   "kind": "twoColumn",
   "title": "Four risks need the board's attention",
   "left": {
    "heading": "Risk",
    "bullets": [
     "Retail customer concentration: top two customers are 58% of revenue",
     "Raw-material price volatility: wheat and dairy forward cover expires in March 2025",
     "Plant 2 delay: late line installation could push first production past June",
     "Labour shortage: chilled-food sector turnover running at 28% nationally"
    ]
   },
   "right": {
    "heading": "Mitigation",
    "bullets": [
     "Active pipeline with two new foodservice accounts, targeting 10% revenue share by end-2025",
     "Procurement team negotiating 12-month forward contracts for wheat and dairy in November",
     "Weekly project calls with equipment supplier; penalty clause activated if delivery slips past 15 December",
     "Pay benchmarking completed; retention bonus scheme proposed for Plant 2 start-up team"
    ]
   },
   "notes": "Customer concentration is the highest-impact risk. Losing either of the top two accounts without replacement would reduce EBITDA by roughly £1.4m. The foodservice pipeline is the primary counter-measure."
  },
  {
   "kind": "section",
   "title": "Decision required",
   "subtitle": "Board approval requested"
  },
  {
   "kind": "bullets",
   "title": "Approve £1.8m for a third production line at Plant 2",
   "bullets": [
    "Demand forecasts from two major retailers support 180k meals per week by Q4 2025, above the two-line capacity of 120k",
    "Adding a third line during installation saves £0.5m versus retrofitting after commissioning",
    "Total Plant 2 budget would rise from £14.5m to £16.3m, funded from existing facilities",
    "Payback period for the incremental line is estimated at 22 months at current margins",
    "If approved today, the supplier can include the third line in the current installation window with no delay to the June go-live"
   ],
   "notes": "The investment case is in the appendix pack circulated on 5 November. The finance director will walk through the numbers before the vote."
  },
  {
   "kind": "closing",
   "title": "Decision: approve £1.8m third-line investment at Plant 2",
   "subtitle": "Resolution required before the supplier's order deadline of 22 November 2024",
   "contact": "CEO / CFO"
  }
 ],
 "version": 1,
 "aspect": "16:9"
};

/** q-board-update: create_deck */
export const softwareBoardUpdate: DeckSpecInput = {
 "title": "Board update",
 "version": 1,
 "aspect": "16:9",
 "theme": {
  "headFont": "Arial",
  "bodyFont": "Arial",
  "colors": {
   "accent": "1D4ED8",
   "accent2": "0891B2",
   "ink": "1F2937",
   "muted": "6B7280",
   "paper": "FFFFFF"
  }
 },
 "slides": [
  {
   "kind": "title",
   "title": "Board update",
   "subtitle": "Key metrics, risks and growth proposal",
   "notes": "Welcome the board. This deck covers our ARR progress, customer base, cash position, a key risk around a customer renewal, and a proposal to open a sales office in Warsaw."
  },
  {
   "kind": "stat",
   "title": "ARR grew 17% year on year",
   "stats": [
    {
     "value": "€3.4M",
     "caption": "Annual recurring revenue (current)"
    },
    {
     "value": "€2.9M",
     "caption": "ARR at end of last year"
    },
    {
     "value": "+17%",
     "caption": "Year-on-year growth"
    },
    {
     "value": "12",
     "caption": "Enterprise customers"
    }
   ],
   "notes": "ARR rose from €2.9M to €3.4M, a €500K increase representing roughly 17% growth. All revenue comes from 12 enterprise accounts."
  },
  {
   "kind": "chart",
   "title": "ARR trajectory",
   "chart": {
    "type": "column",
    "categories": [
     "End of last year",
     "Current"
    ],
    "series": [
     {
      "name": "ARR (€M)",
      "values": [
       2.9,
       3.4
      ]
     }
    ],
    "numFmt": "#,##0.0",
    "unit": "EUR millions",
    "showValues": true
   },
   "takeaway": "Annual recurring revenue increased by €500K, from €2.9M to €3.4M.",
   "notes": "Simple visual to reinforce the growth message. The €500K net increase came from expansion within existing accounts and new logos."
  },
  {
   "kind": "twoColumn",
   "title": "Financial position and runway",
   "left": {
    "heading": "Cash runway",
    "bullets": [
     "18 months of runway at the current burn rate",
     "Provides time to reach next funding milestone",
     "No immediate financing need"
    ]
   },
   "right": {
    "heading": "Revenue quality",
    "bullets": [
     "100% recurring, subscription-based revenue",
     "12 enterprise accounts with multi-year potential",
     "Strong expansion opportunity inside existing base"
    ]
   },
   "notes": "Cash runway of 18 months is calculated at the current monthly burn. If ARR growth continues at this pace, runway extends further."
  },
  {
   "kind": "bullets",
   "title": "Key risk: large customer renewal due in March",
   "bullets": [
    "One significant enterprise renewal is coming up in March",
    "Loss or downsizing of this account would materially affect ARR",
    "Account team is engaged; executive sponsor meetings are scheduled",
    "Contingency: accelerate pipeline to offset potential churn"
   ],
   "notes": "Name the customer verbally if appropriate. Outline the account plan and what the board can do to help, for example introductions at the executive level."
  },
  {
   "kind": "closing",
   "title": "Proposal: open a sales office in Warsaw",
   "subtitle": "We ask the board to approve opening a sales office in Warsaw to expand into Central and Eastern European markets, leveraging our 18-month runway and growing ARR base.",
   "notes": "Warsaw offers a strong tech talent pool and lower operating costs than Western European cities. Outline the proposed budget, headcount (e.g. 2-3 sales reps) and timeline. Ask for a formal board resolution."
  }
 ],
 "slideNumbers": true
};

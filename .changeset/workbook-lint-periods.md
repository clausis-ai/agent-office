---
"@vatsonai/office-compile": patch
---

Fewer false warnings on workbooks. W2 no longer takes a period count for a hard-coded figure: an exponent (`(1+g)^11`) or a period or position argument (`IPMT(r,11,n,pv)`, `EDATE(d,11)`, `CUMIPMT(...,13,24,0)`). Rates and amounts are still found. W8 no longer warns about a chart of a whole total row over time, such as closing cash by month. It still warns when a total sits among the lines it sums.

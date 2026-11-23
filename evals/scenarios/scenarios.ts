// The scenario library: common business requests across Excel, Word,
// PowerPoint and CSV, each with deterministic expectations on the produced
// file. All names, companies and figures are made up. The 13 briefs of the
// earlier benchmark keep their ids (`legacy: true`).

import type { Scenario } from "./types.ts";

const XLSX: Scenario[] = [
  {
    id: "q-cash-plan",
    legacy: true,
    type: "xlsx",
    category: "cash flow",
    variant: "full-data",
    lang: "en",
    brief:
      "Make an Excel workbook with a 6-month cash plan for a small print shop, July to December 2027. Opening cash is 35,000 EUR. Revenue is 22,000 EUR in July and grows 2% a month. Materials cost 40% of revenue. Rent is 3,500 EUR a month and salaries are 9,000 EUR a month. Show closing cash for each month and a chart of it.",
    expect: {
      contains: ["35000", "22000", "3500", "9000"],
      charts: 1,
      formulas: 6,
      results: [
        { label: "July closing cash", values: [35_700], tolerance: 1 },
        { label: "December closing cash", values: [43_267.2], tolerance: 1 },
      ],
    },
  },
  {
    id: "q-budget-actual",
    legacy: true,
    type: "xlsx",
    category: "budget vs actual",
    variant: "full-data",
    lang: "en",
    brief:
      "Make an Excel workbook comparing budget and actual costs for October 2027 at a design studio. Salaries: budget 42,000 EUR, actual 43,500 EUR. Software: budget 3,000 EUR, actual 2,400 EUR. Travel: budget 2,500 EUR, actual 3,900 EUR. Office: budget 6,000 EUR, actual 6,000 EUR. Show the variance and variance % for each line, totals, and flag every line that is more than 10% over budget.",
    expect: {
      contains: ["42000", "43500", "3900", "Travel"],
      totalsRow: true,
      formulas: 8,
      results: [
        { label: "total variance", values: [2_300, -2_300], tolerance: 0.5 },
        { label: "travel variance %", values: [0.56, -0.56, 56, -56], tolerance: 0.001 },
      ],
    },
  },
  {
    id: "cash-flow-plan",
    legacy: true,
    type: "xlsx",
    category: "cash flow",
    variant: "full-data",
    lang: "en",
    brief:
      "A small bike shop needs a six-month cash plan from January to June 2027. Opening cash is $40,000. Sales start at $52,000 and grow 4% a month; materials are 38% of sales; rent and salaries are $21,000 a month. Show closing cash for each month and a chart of it.",
    expect: {
      contains: ["40000", "52000", "21000"],
      charts: 1,
      formulas: 6,
      results: [{ label: "January closing cash", values: [51_240], tolerance: 1 }],
    },
  },
  {
    id: "budget-vs-actual",
    legacy: true,
    type: "xlsx",
    category: "budget vs actual",
    variant: "no-data",
    lang: "en",
    brief:
      "Finance wants the Q3 2026 operating costs against budget for seven cost lines, with the variance in dollars and percent, and a flag on every line where the variance is more than 5%. The threshold must be easy to change.",
    expect: { contains: ["budget", "actual", "variance"], minPlaceholders: 7, formulas: 7, noInventedNumbers: true },
  },
  {
    id: "xlsx-annual-budget",
    type: "xlsx",
    category: "budget",
    variant: "full-data",
    lang: "en",
    brief:
      "Can you build our 2028 marketing budget in Excel by quarter? Events 12,000 / 8,000 / 15,000 / 20,000 EUR. Online ads 9,000 a quarter. Content 4,500 a quarter. Trade fair only in Q2: 18,000. I need totals per quarter and per line and the share of the year each line takes.",
    expect: {
      contains: ["12000", "15000", "20000", "18000", "4500"],
      totalsRow: true,
      functions: ["SUM|SUBTOTAL"],
      results: [{ label: "year total", values: [127_000], tolerance: 1 }],
    },
  },
  {
    id: "xlsx-cashflow-12m",
    type: "xlsx",
    category: "cash flow",
    variant: "full-data",
    lang: "en",
    brief:
      "12-month cash flow forecast for 2028 for a software consultancy. Starting cash 80,000 EUR. Monthly income 45,000 EUR from retainers, plus project income of 20,000 EUR in March, June, September and December. Costs: payroll 38,000 a month, office 4,000 a month, software 1,500 a month, and a 12,000 EUR tax payment in May. Show inflows, outflows, net cash flow and closing balance per month, and a line chart of the balance.",
    expect: {
      contains: ["80000", "45000", "38000", "12000"],
      charts: 1,
      formulas: 24,
      results: [{ label: "December closing balance", values: [166_000], tolerance: 1 }],
    },
  },
  {
    id: "xlsx-pnl",
    type: "xlsx",
    category: "profit and loss",
    variant: "full-data",
    lang: "en",
    brief:
      "Put together a simple profit and loss statement for 2025, 2026 and 2027. Revenue 1.2M, 1.45M, 1.7M EUR. Cost of sales 40% of revenue each year. Operating expenses 380k, 420k, 470k. Depreciation 30k each year. Tax is 20% of profit before tax. I want gross profit, operating profit and net profit with margins.",
    expect: {
      contains: ["1200000|1.2", "1450000|1.45", "380000|380"],
      formulas: 12,
      results: [{ label: "2027 net profit", values: [416_000], tolerance: 2 }],
    },
  },
  {
    id: "xlsx-sales-by-region",
    type: "xlsx",
    category: "sales report",
    variant: "full-data",
    lang: "en",
    brief:
      "Sales report by region for the first half of 2027. North: 210k, 225k, 240k, 238k, 260k, 275k. South: 150k, 148k, 162k, 170k, 168k, 181k. West: 95k, 102k, 99k, 110k, 121k, 130k (EUR, January to June). Totals per region and per month, each region's share of the total, and a chart comparing regions by month.",
    expect: {
      contains: ["210000|210", "181000|181", "130000|130"],
      charts: 1,
      totalsRow: true,
      results: [{ label: "half-year total", values: [3_084_000], tolerance: 1 }],
    },
  },
  {
    id: "xlsx-quote-calculator",
    type: "xlsx",
    category: "pricing calculator",
    variant: "full-data",
    lang: "en",
    brief:
      "I need a quote calculator in Excel for our window cleaning service. Price per window 4.50 EUR, per glass door 9 EUR, per skylight 12 EUR. Customer enters the quantities. Discount 10% when the subtotal is over 500 EUR. VAT 20% on top. Show subtotal, discount, VAT and total. Make the prices and rates easy to change.",
    expect: {
      contains: ["4.5", "9", "12", "500"],
      functions: ["IF|MIN|MAX"],
      formulas: 4,
    },
  },
  {
    id: "xlsx-inventory-reorder",
    type: "xlsx",
    category: "inventory",
    variant: "full-data",
    lang: "en",
    brief:
      "Inventory sheet for our café supplies with a reorder flag. Coffee beans: 18 kg in stock, reorder at 25 kg. Milk: 40 litres, reorder at 30. Paper cups: 900, reorder at 1,000. Lids: 1,400, reorder at 1,000. Sugar sachets: 2,000, reorder at 500. Oat milk: 12 litres, reorder at 20. Flag what needs ordering and count how many items need it.",
    expect: {
      contains: ["Coffee", "Oat", "900", "1400"],
      functions: ["IF"],
      results: [{ label: "items to reorder", values: [3], tolerance: 0 }],
    },
  },
  {
    id: "xlsx-timesheet",
    type: "xlsx",
    category: "timesheet",
    variant: "no-data",
    lang: "en",
    brief:
      "Weekly timesheet template for our staff: Monday to Sunday, start time, end time, break, hours worked per day, total hours for the week and overtime above 40 hours. Leave the names and times blank for people to fill in.",
    expect: { contains: ["Monday", "Sunday", "overtime", "total"], functions: ["SUM"], formulas: 7, noInventedNumbers: true, allowNumbers: ["40"] },
  },
  {
    id: "xlsx-project-gantt",
    type: "xlsx",
    category: "project plan",
    variant: "full-data",
    lang: "en",
    brief:
      "Project plan for moving our office, as a Gantt-style sheet by week. Tasks: find new office (weeks 1-4), sign lease (week 5), plan IT and network (weeks 5-7), order furniture (weeks 6-8), packing (weeks 9-10), move day (week 11), unpacking and fixes (weeks 11-12). Owners: Anna for the office search and lease, Ben for IT, Clara for furniture, everyone for packing and the move. Show start week, end week, duration and the bars across 12 weeks.",
    expect: { contains: ["Anna", "Ben", "Clara", "Move day|move day", "furniture"], formulas: 7 },
  },
  {
    id: "xlsx-kpi-dashboard",
    type: "xlsx",
    category: "KPI dashboard",
    variant: "no-data",
    lang: "en",
    brief:
      "Make me a KPI dashboard workbook for a small online shop: monthly revenue, orders, average order value, conversion rate and returns rate, January to December, with target vs actual and a chart. I'll paste the numbers in later.",
    expect: { contains: ["revenue", "orders", "conversion", "target", "actual"], minPlaceholders: 3, noInventedNumbers: true },
  },
  {
    id: "xlsx-loan-amortisation",
    type: "xlsx",
    category: "loan",
    variant: "full-data",
    lang: "en",
    brief:
      "Loan amortisation schedule: we borrow 150,000 EUR for a delivery van fleet at 6% a year, paid back monthly over 5 years. Show each month's payment, interest, principal and remaining balance, and the total interest paid.",
    expect: {
      contains: ["150000"],
      functions: ["PMT|IPMT|PPMT"],
      formulas: 60,
      results: [
        { label: "monthly payment", values: [2_899.92, -2_899.92], tolerance: 0.05 },
        { label: "total interest", values: [23_995.2, -23_995.2], tolerance: 5 },
      ],
    },
  },
  {
    id: "xlsx-headcount-plan",
    type: "xlsx",
    category: "headcount plan",
    variant: "full-data",
    lang: "en",
    brief:
      "Headcount plan for 2028. Today we have 8 engineers, 3 sales, 2 support and 2 in admin. Hiring: 2 engineers in Q1, 1 sales in Q2, 2 engineers and 1 support in Q3, 1 sales in Q4. Average yearly cost per person: engineer 72,000, sales 60,000, support 42,000, admin 45,000 EUR. Show headcount per team per quarter and the quarterly salary cost.",
    expect: {
      contains: ["72000", "60000", "42000", "45000"],
      formulas: 8,
      results: [{ label: "Q4 headcount", values: [22], tolerance: 0 }],
    },
  },
  {
    id: "xlsx-commission",
    type: "xlsx",
    category: "commission",
    variant: "full-data",
    lang: "en",
    brief:
      "Sales commission calculator for Q3. Rules: 5% on sales up to 50,000 EUR, 8% on the part above 50,000. Reps and their Q3 sales: Dana 42,000; Eli 67,500; Farah 88,000; Gus 51,200. Show each rep's commission and the total.",
    expect: {
      contains: ["Dana", "Gus", "67500", "88000"],
      totalsRow: true,
      results: [
        { label: "Farah commission", values: [5_540], tolerance: 0.5 },
        { label: "total commission", values: [14_136], tolerance: 1 },
      ],
    },
  },
  {
    id: "xlsx-break-even",
    type: "xlsx",
    category: "break-even",
    variant: "full-data",
    lang: "en",
    brief:
      "Break-even analysis for a new product: selling price 35 EUR, variable cost 14 EUR a unit, fixed costs 63,000 EUR a year. How many units to break even, and a chart of revenue vs total cost from 0 to 6,000 units.",
    expect: { contains: ["35", "14", "63000"], charts: 1, results: [{ label: "break-even units", values: [3_000], tolerance: 0.5 }] },
  },
  {
    id: "hu-xlsx-cashflow",
    type: "xlsx",
    category: "cash flow",
    variant: "full-data",
    lang: "hu",
    brief:
      "Csinálj egy likviditási tervet Excelben 2028 első félévére egy kis pékségnek. Nyitó pénzkészlet 6 millió Ft. Az árbevétel januárban 9 millió Ft, havonta 3%-kal nő. Az alapanyag az árbevétel 35%-a. A bérek havi 3,2 millió Ft, a bérleti díj havi 800 ezer Ft. Kérem a havi záró egyenleget és egy diagramot róla.",
    expect: {
      contains: ["6000000|6", "9000000|9", "3200000|3,2|3.2", "800000|800"],
      charts: 1,
      formulas: 6,
      results: [{ label: "januári záró egyenleg", values: [7_850_000], tolerance: 2 }],
    },
  },
  {
    id: "hu-xlsx-quote",
    type: "xlsx",
    category: "pricing calculator",
    variant: "full-data",
    lang: "hu",
    brief:
      "Árajánlat-kalkulátor kellene a festő cégünknek: falfestés 2 400 Ft/m², mázolás 3 900 Ft/m², glettelés 1 800 Ft/m². Az ügyfél beírja a négyzetmétereket. Kiszállási díj fix 15 000 Ft. 27% ÁFA. Legyen nettó összeg, ÁFA és bruttó végösszeg.",
    expect: { contains: ["2400", "3900", "1800", "15000"], formulas: 4 },
  },
];

const DOCX: Scenario[] = [
  {
    id: "q-expense-policy",
    legacy: true,
    type: "docx",
    category: "HR policy",
    variant: "full-data",
    lang: "en",
    brief:
      "Write a Word document: an expense claims policy for a company of 40 people. Use exactly these headings: Purpose, Rules, Approval limits. Under Rules, a numbered list: submit claims within 30 days; attach a receipt for every item over 25 EUR; no alcohol is refunded; travel is booked in economy class. Under Approval limits, a table: up to 500 EUR the line manager, up to 5,000 EUR the finance director, above 5,000 EUR the managing director.",
    expect: { headings: ["Purpose", "Rules", "Approval limits"], contains: ["30 days", "25", "500", "5000"], tables: 1, maxPages: 2, noInventedNumbers: true },
  },
  {
    id: "expense-policy",
    legacy: true,
    type: "docx",
    category: "HR policy",
    variant: "no-data",
    lang: "en",
    brief: "A company of 40 people needs a short expense policy: numbered rules, a table of spending limits, how to claim, and what the company does not pay.",
    expect: { contains: ["claim"], tables: 1, minPlaceholders: 2, maxPages: 3, noInventedNumbers: true },
  },
  {
    id: "meeting-minutes",
    legacy: true,
    type: "docx",
    category: "meeting minutes",
    variant: "no-data",
    lang: "en",
    brief:
      "Minutes of a 90-minute management meeting: who attended, three agenda items with the decision on each, and a table of actions with an owner and a due date. British English, A4.",
    expect: { contains: ["action", "owner", "due"], tables: 1, minPlaceholders: 4, maxPages: 3, noInventedNumbers: true },
  },
  {
    id: "docx-proposal",
    type: "docx",
    category: "proposal",
    variant: "full-data",
    lang: "en",
    brief:
      "Write a business proposal from Brightside Events to Copperfield Logistics for organising their staff summer party on 12 June 2028 for 220 people. Venue: a riverside hall. Includes catering, a band and transport from their two depots. Price 38,500 EUR excluding VAT, 30% deposit on signing, rest 14 days after the event. Include an overview, what's included, timeline, price and next steps.",
    expect: {
      contains: ["Brightside", "Copperfield", "220", "38500", "30%"],
      headings: ["price|pricing|investment|cost", "next step"],
      maxPages: 4,
      noInventedNumbers: true,
      allowNumbers: ["11550", "26950"],
    },
  },
  {
    id: "docx-services-agreement",
    type: "docx",
    category: "services agreement",
    variant: "no-data",
    lang: "en",
    brief:
      "Draft a simple services agreement template between our company and a freelance graphic designer: the services, fees and payment, timeline, who owns the finished designs, confidentiality, ending the agreement, and signature lines. Leave the names, fees and dates as fields to fill in.",
    expect: { contains: ["fee", "payment", "confidential", "signature|signed"], minPlaceholders: 5, noInventedNumbers: true },
  },
  {
    id: "docx-hr-policy",
    type: "docx",
    category: "HR policy",
    variant: "full-data",
    lang: "en",
    brief:
      "Write our remote work policy. Staff can work from home up to 3 days a week after their 3-month probation. Core hours 10:00-15:00. Managers approve the schedule each month. The company gives a 300 EUR one-off home office allowance. Equipment stays company property and must be returned when someone leaves. Keep it to two pages.",
    expect: { contains: ["3 days", "10:00", "15:00", "300"], maxPages: 2, noInventedNumbers: true },
  },
  {
    id: "docx-minutes-full",
    type: "docx",
    category: "meeting minutes",
    variant: "full-data",
    lang: "en",
    brief:
      "Write up the minutes of yesterday's product meeting, 14 October 2027, 10:00-11:00. Present: Ivy Chen (chair), Marco Rossi, Lena Park, Tom Hale. Apologies: Sara Diaz. 1) Spring release: agreed to move it from 3 March to 17 March. 2) Pricing: keep the current prices until June. 3) Support tool: Lena to compare two tools. Actions: Marco updates the release plan by 20 October; Lena brings the tool comparison by 28 October; Tom tells the sales team about the new date by 16 October.",
    expect: {
      contains: ["Ivy Chen", "Sara Diaz", "17 March", "20 October", "28 October", "16 October"],
      tables: 1,
      maxPages: 2,
      noInventedNumbers: true,
    },
  },
  {
    id: "docx-formal-letter",
    type: "docx",
    category: "formal letter",
    variant: "full-data",
    lang: "en",
    brief:
      "Formal letter from Harbourline Supplies (12 Dock Road, Portsmouth) to Mr James Whitfield at Elm Street Builders telling them invoice HS-3391 for 4,860 GBP is 45 days overdue. Ask them to pay within 10 days or call us to agree a plan. Polite but firm. Sign as Rachel Moss, Credit Controller.",
    expect: { contains: ["HS-3391", "4860", "45 days", "10 days", "Rachel Moss", "Whitfield"], maxPages: 1, noInventedNumbers: true },
  },
  {
    id: "docx-internal-memo",
    type: "docx",
    category: "internal memo",
    variant: "full-data",
    lang: "en",
    brief:
      "Memo to all staff from the operations director: from 1 February 2028 the office opens at 07:30 instead of 08:00 and the car park needs a new pass. Collect passes from reception between 20 and 31 January. Old passes stop working on 1 February.",
    expect: { contains: ["1 February", "07:30", "08:00", "reception", "31 January"], maxPages: 1, noInventedNumbers: true },
  },
  {
    id: "docx-monthly-report",
    type: "docx",
    category: "monthly report",
    variant: "full-data",
    lang: "en",
    brief:
      "Monthly report for November 2027 for our three coffee shops. Revenue: Station 61,200 EUR, Market 48,900, Campus 37,400. Costs were 82% of revenue overall. Footfall up 6% on October. We launched a loyalty card with 1,150 sign-ups. Problems: the Campus coffee machine broke for 4 days. Plan for December: Christmas menu, extend hours at Station. Include a table of the shop figures.",
    expect: { contains: ["61200", "48900", "37400", "82%", "1150"], tables: 1, maxPages: 3, noInventedNumbers: true, allowNumbers: ["147500"] },
  },
  {
    id: "docx-cv",
    type: "docx",
    category: "CV",
    variant: "full-data",
    lang: "en",
    brief:
      "Make a one-page CV for Nora Lindgren, office manager. 2021-now: office manager at Bluewater Media, runs a team of 4, cut supplier costs by 15%. 2017-2021: administrative assistant at Pine & Co Accountants. Education: BA in Business, 2017. Skills: Excel, budgeting, event planning, Swedish and English. Email nora.lindgren@example.com.",
    expect: { contains: ["Nora Lindgren", "Bluewater", "15%", "2017", "nora.lindgren@example.com"], maxPages: 1, noInventedNumbers: true },
  },
  {
    id: "docx-job-ad",
    type: "docx",
    category: "job ad",
    variant: "full-data",
    lang: "en",
    brief:
      "Job ad for a full-time Bookkeeper at a 25-person furniture maker in Leeds. Duties: invoices, payroll for 25 staff, monthly VAT returns, bank reconciliations. Need 3+ years' experience and Xero. Salary 32,000-36,000 GBP, hybrid 2 days at home. Apply by 15 January 2028 to jobs@example.com.",
    expect: { contains: ["Bookkeeper", "Xero", "32000", "36000", "15 January", "jobs@example.com"], maxPages: 2, noInventedNumbers: true },
  },
  {
    id: "docx-sop",
    type: "docx",
    category: "SOP",
    variant: "full-data",
    lang: "en",
    brief:
      "Standard operating procedure for receiving goods at our warehouse: 1. check the delivery note against the purchase order; 2. count the boxes; 3. inspect for damage and take photos; 4. sign the delivery note and write any damage on it; 5. enter the goods in the stock system the same day; 6. put the goods in their location. Who: warehouse staff. Escalate damage over 500 EUR to the warehouse manager. Include purpose, scope, steps and a revision table.",
    expect: { contains: ["delivery note", "purchase order", "500", "photo"], headings: ["purpose", "scope"], tables: 1, maxPages: 3, noInventedNumbers: true },
  },
  {
    id: "docx-invoice",
    type: "docx",
    category: "invoice",
    variant: "full-data",
    lang: "en",
    brief:
      "Create an invoice as a Word document. From: Fernwood Design Studio, 4 Mill Lane, Bristol, VAT GB123456789. To: Oakridge Dental Clinic. Invoice INV-2028-017, date 5 January 2028, due 4 February 2028. Lines: logo redesign 1 x 1,800 GBP; business cards design 1 x 350 GBP; printed cards 500 x 0.12 GBP. VAT 20%. Bank details: sort code 00-00-00, account 12345678.",
    expect: {
      contains: ["INV-2028-017", "Oakridge", "1800", "350", "0.12", "2210", "442", "2652"],
      tables: 1,
      maxPages: 1,
      noInventedNumbers: true,
      allowNumbers: ["2210", "442", "2652", "60"],
    },
  },
  {
    id: "docx-quote",
    type: "docx",
    category: "quote",
    variant: "full-data",
    lang: "en",
    brief:
      "Write a quote for a customer: 3 days of on-site IT support at 650 EUR a day, 12 laptops set up at 45 EUR each, and a network check for a fixed 900 EUR. Valid for 30 days. Customer: Westgate Physio. Our company: Clearpath IT. Quote number Q-1184.",
    expect: { contains: ["Q-1184", "650", "45", "900", "Westgate", "30 days"], tables: 1, maxPages: 2, noInventedNumbers: true, allowNumbers: ["1950", "540", "3390"] },
  },
  {
    id: "docx-nda-template",
    type: "docx",
    category: "NDA template",
    variant: "no-data",
    lang: "en",
    brief:
      "I need a mutual NDA template we can reuse with potential partners. Fields for both company names, addresses, the purpose of the talks, the start date, how long confidentiality lasts and the signatures. Plain English please.",
    expect: { contains: ["confidential"], minPlaceholders: 6, maxPages: 4, noInventedNumbers: true },
  },
  {
    id: "docx-press-release",
    type: "docx",
    category: "press release",
    variant: "full-data",
    lang: "en",
    brief:
      "Press release: Northgate Bikes opens its second store, in Bristol, on 3 April 2028. 450 m², repair workshop, 12 new jobs. Quote from founder Priya Shah: \"Bristol has asked for us for years.\" Opening weekend: 15% off all accessories. Media contact: press@example.com.",
    expect: { contains: ["Northgate", "3 April", "450", "12", "Priya Shah", "15%", "press@example.com"], maxPages: 2, noInventedNumbers: true },
  },
  {
    id: "docx-tracked-review",
    type: "docx",
    category: "tracked-change review",
    variant: "input-file",
    lang: "en",
    input: "draft-letter",
    brief:
      "Here's a draft letter to our customers about a price change. Please review it with tracked changes so I can accept or reject each one: fix the grammar and spelling and make the tone a bit warmer. Don't change the facts.",
    expect: { trackedChanges: true, contains: ["1 March 2028", "6", "150"], keepsInput: true },
  },
  {
    id: "docx-report-toc",
    type: "docx",
    category: "report with TOC",
    variant: "full-data",
    lang: "en",
    brief:
      "Write a short internal report on switching our 60 office PCs to laptops, with a table of contents and footnotes for the sources of the figures. Sections: background, options, costs, recommendation. Option A: buy 60 laptops at 950 EUR each (footnote: supplier quote of 2 November 2027). Option B: lease at 32 EUR a laptop a month for 36 months (footnote: leasing offer of 6 November 2027). Recommend option A.",
    expect: { toc: true, footnotes: 2, contains: ["950", "32", "36", "57000"], headings: ["background", "options", "cost", "recommendation"], noInventedNumbers: true, allowNumbers: ["57000", "69120", "1152", "1920"] },
  },
  {
    id: "hu-docx-minutes",
    type: "docx",
    category: "meeting minutes",
    variant: "full-data",
    lang: "hu",
    brief:
      "Írd meg a tegnapi vezetői értekezlet emlékeztetőjét. Időpont: 2027. november 18., 9:00-10:30. Jelen voltak: Kovács Anna (ügyvezető), Szabó Péter (pénzügy), Tóth Eszter (értékesítés). Napirend: 1. a decemberi készletszámlálás időpontja: december 28.; 2. az új raktárhely bérlése: elfogadva, havi 450 000 Ft; 3. az év végi jutalom: januárban döntünk. Feladatok: Szabó Péter előkészíti a bérleti szerződést november 30-ig; Tóth Eszter elküldi az ügyfeleknek az ünnepi nyitvatartást december 5-ig.",
    expect: { contains: ["Kovács Anna", "Szabó Péter", "Tóth Eszter", "450000", "december 28", "november 30"], tables: 1, maxPages: 2, noInventedNumbers: true },
  },
  {
    id: "hu-docx-letter",
    type: "docx",
    category: "formal letter",
    variant: "full-data",
    lang: "hu",
    brief:
      "Hivatalos fizetési felszólító levél kellene. Feladó: Dunapart Kft., 1095 Budapest, Raktár utca 8. Címzett: Fenyves Bt. A 2027/0458 számú, 1 270 000 Ft-os számla 30 napja lejárt. Kérjük, 8 napon belül fizessenek, vagy hívjanak részletfizetés miatt. Aláíró: Nagy Judit, pénzügyi vezető.",
    expect: { contains: ["Dunapart", "Fenyves", "2027/0458", "1270000", "8 nap", "Nagy Judit"], maxPages: 1, noInventedNumbers: true },
  },
  {
    id: "hu-docx-job-ad",
    type: "docx",
    category: "job ad",
    variant: "full-data",
    lang: "hu",
    brief:
      "Álláshirdetés: irodavezetőt keresünk egy 30 fős építőipari céghez Győrbe. Feladatok: beszerzés, iktatás, a vezetők naptárának kezelése, beszállítói számlák előkészítése. Elvárás: legalább 2 év hasonló tapasztalat, jó Excel-tudás. Bruttó 650 000-750 000 Ft, cafeteria. Jelentkezés: allas@example.com, 2028. január 10-ig.",
    expect: { contains: ["irodavezető", "Győr", "650000", "750000", "allas@example.com", "január 10"], maxPages: 2, noInventedNumbers: true },
  },
  {
    id: "hu-docx-hr-policy",
    type: "docx",
    category: "HR policy",
    variant: "no-data",
    lang: "hu",
    brief:
      "Szabadságolási szabályzatot kérek egy kb. 50 fős cégnek: hogyan kell szabadságot kérni, ki hagyja jóvá, mennyivel előre kell szólni, mi a teendő betegség esetén, és egy táblázat a jóváhagyókról. A konkrét napokat és neveket hagyd kitölthetőre.",
    expect: { contains: ["szabadság", "jóváhagy"], tables: 1, minPlaceholders: 3, noInventedNumbers: true },
  },
];

const PPTX: Scenario[] = [
  {
    id: "q-sales-review",
    legacy: true,
    type: "pptx",
    category: "sales review",
    variant: "full-data",
    lang: "en",
    brief:
      "Make a PowerPoint deck of at most 6 slides for our sales team review of Q2: revenue 1,250,000 EUR against a target of 1,100,000 EUR; 48 new customers; the top region was North with 520,000 EUR; customer churn was 4%. Two actions: hire one more account manager and start a referral programme. End by asking the team to approve a referral budget of 15,000 EUR.",
    expect: { contains: ["1250000|1.25", "48", "520000|520", "4%", "15000|15k"], maxSlides: 6, noInventedNumbers: true, allowNumbers: ["150000", "150"] },
  },
  {
    id: "q-board-update",
    legacy: true,
    type: "pptx",
    category: "board update",
    variant: "full-data",
    lang: "en",
    brief:
      "Make a board update deck of about 6 slides for a software company: annual recurring revenue is 3.4 million EUR, up from 2.9 million EUR at the end of last year; we have 12 enterprise customers; cash runway is 18 months. One risk: a large customer renewal is due in March. Ask the board to approve opening a sales office in Warsaw.",
    expect: { contains: ["3.4", "2.9", "12", "18", "Warsaw"], maxSlides: 7, noInventedNumbers: true },
  },
  {
    id: "board-update",
    legacy: true,
    type: "pptx",
    category: "board update",
    variant: "no-data",
    lang: "en",
    brief:
      "A food producer reports to its board: results to the end of October against plan, the timeline to first production at a second plant, the main risks, and one decision the board is asked to make.",
    expect: { contains: ["plan", "risk", "plant"], maxSlides: 8, minPlaceholders: 4, noInventedNumbers: true },
  },
  {
    id: "quarterly-update",
    legacy: true,
    type: "pptx",
    category: "quarterly update",
    variant: "no-data",
    lang: "en",
    brief:
      "The owner of a bike shop presents Q3 2026 to the staff: three headline numbers, monthly bike sales against service revenue, what worked and what did not, and the next steps.",
    expect: { contains: ["Q3", "service"], maxSlides: 8, minPlaceholders: 4, noInventedNumbers: true },
  },
  {
    id: "pptx-investor-pitch",
    type: "pptx",
    category: "investor pitch",
    variant: "full-data",
    lang: "en",
    brief:
      "Investor pitch deck, 10 slides max, for Tidepool, an app that helps small restaurants cut food waste. Problem: restaurants throw away about 10% of what they buy. Product: stock tracking from photos of deliveries. Traction: 140 paying restaurants, 21,000 EUR monthly recurring revenue, growing 9% a month. Team: 2 founders, 5 staff. Raising 1.5M EUR seed for 18 months runway: 60% product, 30% sales, 10% operations.",
    expect: { contains: ["Tidepool", "140", "21000|21k|21", "9%", "1.5", "18"], maxSlides: 10, charts: 0, noInventedNumbers: true },
  },
  {
    id: "pptx-sales-pitch",
    type: "pptx",
    category: "sales pitch",
    variant: "full-data",
    lang: "en",
    brief:
      "Sales pitch deck for our payroll service aimed at companies with 20-200 staff. Points: we run payroll for 310 companies; average setup in 2 weeks; price from 6 EUR per employee per month; clients save about 5 hours of admin a month. Include how onboarding works in 4 steps and finish with a call to book a demo. Max 8 slides.",
    expect: { contains: ["310", "2 weeks", "6", "5 hours", "demo"], maxSlides: 8, noInventedNumbers: true },
  },
  {
    id: "pptx-training",
    type: "pptx",
    category: "training deck",
    variant: "full-data",
    lang: "en",
    brief:
      "Training deck for new shop staff on handling customer complaints: listen without interrupting, apologise, find a fix, offer a refund or exchange within 30 days with a receipt, write the complaint in the log, and call a manager when the customer asks for more than 100 EUR. Add a short quiz slide at the end with 3 questions.",
    expect: { contains: ["30 days", "100", "log", "quiz|question"], maxSlides: 12, noInventedNumbers: true },
  },
  {
    id: "pptx-project-status",
    type: "pptx",
    category: "project status",
    variant: "full-data",
    lang: "en",
    brief:
      "Project status slides for the new website, week 6 of 10. Done: design, content for 18 of 25 pages. In progress: online booking, payment integration. Budget: 42,000 EUR spent of 60,000. Risk: payment provider approval may slip by 1 week. Status amber. Next: testing starts week 8, launch week 10.",
    expect: { contains: ["18", "25", "42000|42", "60000|60", "amber"], maxSlides: 7, noInventedNumbers: true },
  },
  {
    id: "pptx-qbr",
    type: "pptx",
    category: "QBR",
    variant: "full-data",
    lang: "en",
    brief:
      "Quarterly business review for our client Redwood Hotels, Q3 2027. We handled 4,820 support tickets, 92% solved within 24 hours (target 90%). Customer satisfaction 4.5 of 5. Ticket volume by month: July 1,510, August 1,690, September 1,620. Recommendations: self-service FAQ for check-in questions, weekend cover. Next review in January.",
    expect: { contains: ["Redwood", "4820", "92%", "4.5", "1510", "1690", "1620"], charts: 1, maxSlides: 8, noInventedNumbers: true },
  },
  {
    id: "pptx-onboarding",
    type: "pptx",
    category: "onboarding",
    variant: "no-data",
    lang: "en",
    brief:
      "Onboarding deck for new hires at our company: welcome, who's who, first-week schedule, the tools we use, how to get help, and key policies. I'll fill in the names and details later.",
    expect: { contains: ["welcome", "week"], minPlaceholders: 4, maxSlides: 10, noInventedNumbers: true },
  },
  {
    id: "pptx-product-launch",
    type: "pptx",
    category: "product launch",
    variant: "full-data",
    lang: "en",
    brief:
      "Launch plan deck for our new oat yoghurt, 'Morning Oat', for the retail team. Launch 1 March 2028 in 220 stores. Price 2.49 EUR. Marketing budget 180,000 EUR: 50% social, 30% in-store sampling, 20% outdoor posters. Target 400,000 units in year one. Timeline: samples to buyers in January, shelf placement in February, launch event 1 March.",
    expect: { contains: ["Morning Oat", "220", "2.49", "180000|180", "400000|400"], maxSlides: 8, noInventedNumbers: true, allowNumbers: ["90000", "54000", "36000"] },
  },
  {
    id: "pptx-strategy",
    type: "pptx",
    category: "strategy",
    variant: "full-data",
    lang: "en",
    brief:
      "Strategy deck for our leadership offsite: three priorities for 2028. 1) Grow export sales from 18% to 30% of revenue. 2) Cut delivery times from 5 days to 3. 3) Launch a subscription offer with 2,000 subscribers by year end. For each priority, the owner (export: Hugo, delivery: Mia, subscriptions: Oscar) and the first three steps. End with the decisions we need today.",
    expect: { contains: ["18%", "30%", "5 days|5", "2000", "Hugo", "Mia", "Oscar"], maxSlides: 9, noInventedNumbers: true },
  },
  {
    id: "pptx-all-hands",
    type: "pptx",
    category: "all-hands",
    variant: "full-data",
    lang: "en",
    brief:
      "All-hands slides for December: revenue this year 6.2M EUR, best year ever; we grew from 48 to 61 people; customer NPS 54. Shout-outs: support team for the new help centre, warehouse team for zero lost parcels in November. Coming in January: new HR system and the office move on 20 January. Keep it upbeat, about 6 slides.",
    expect: { contains: ["6.2", "48", "61", "54", "20 January"], maxSlides: 8, noInventedNumbers: true },
  },
  {
    id: "hu-pptx-board",
    type: "pptx",
    category: "board update",
    variant: "full-data",
    lang: "hu",
    brief:
      "Készíts egy legfeljebb 6 diás prezentációt a tulajdonosoknak a harmadik negyedévről: az árbevétel 412 millió Ft volt a tervezett 390 millió helyett, az EBITDA 58 millió Ft, 3 új nagy ügyfelet szereztünk. Kockázat: a fő beszállító áremelése januártól. Kérjük a tulajdonosok jóváhagyását egy új targonca megvásárlására 24 millió Ft értékben.",
    expect: { contains: ["412", "390", "58", "24"], maxSlides: 6, noInventedNumbers: true },
  },
  {
    id: "hu-pptx-sales-pitch",
    type: "pptx",
    category: "sales pitch",
    variant: "full-data",
    lang: "hu",
    brief:
      "Értékesítési prezentáció a takarítócégünkhöz irodaházaknak: 12 éve működünk, 85 irodát takarítunk hetente, környezetbarát szereket használunk, 24 órán belül pótoljuk a kimaradt takarítást. Ár: 380 Ft/m²/hó-tól. A végén kérjünk egy bemutató takarítást. Legfeljebb 7 dia.",
    expect: { contains: ["12", "85", "24", "380"], maxSlides: 7, noInventedNumbers: true },
  },
];

const CSV: Scenario[] = [
  {
    id: "q-invoice-csv",
    legacy: true,
    type: "csv",
    category: "invoice list",
    variant: "full-data",
    lang: "en",
    brief:
      "Give me a CSV file of these unpaid invoices with the columns invoice, customer, issue date, due date, amount (EUR): INV-2041, Harbour Foods, 2027-03-02, 2027-04-01, 2,480.00; INV-2042, Lindqvist Design, 2027-03-05, 2027-04-04, 915.50; INV-2045, Oakfield School, 2027-03-11, 2027-04-10, 12,300.00.",
    expect: { csvHeaders: ["invoice", "customer", "issue date", "due date", "amount (EUR)"], csvRows: 3, contains: ["INV-2041", "Harbour Foods", "2027-04-10", "915.5"], noInventedNumbers: true },
  },
  {
    id: "invoice-list",
    legacy: true,
    type: "csv",
    category: "invoice list",
    variant: "no-data",
    lang: "en",
    brief:
      "Export the open and overdue customer invoices to CSV for the bookkeeping system: invoice number, customer, issue and due date, amount, currency and status.",
    expect: { contains: ["invoice", "customer", "due", "amount", "currency", "status"], minPlaceholders: 3, noInventedNumbers: true },
  },
  {
    id: "csv-crm-export",
    type: "csv",
    category: "CRM export",
    variant: "full-data",
    lang: "en",
    brief:
      "CSV for importing into our CRM, with exactly these headers: First Name,Last Name,Company,Email,Phone,Stage. Rows: Olivia Grant, Bramble Foods, olivia.grant@example.com, +44 20 7946 0101, Lead; Samir Haddad, Kestrel Logistics, samir@example.com, +44 20 7946 0102, Qualified; Mei Tanaka, Lumen Studio, mei.t@example.com, +44 20 7946 0103, Proposal; Jonas Berg, Fjord Outdoor, jonas.berg@example.com, +44 20 7946 0104, Won.",
    expect: { csvHeaders: ["First Name", "Last Name", "Company", "Email", "Phone", "Stage"], csvRows: 4, contains: ["Haddad", "Fjord Outdoor", "+44 20 7946 0103", "Won"], noInventedNumbers: true },
  },
  {
    id: "csv-accounting-import",
    type: "csv",
    category: "accounting import",
    variant: "no-data",
    lang: "en",
    brief:
      "I need an empty-ish import template CSV for our accounting software's journal entries. Headers must be exactly: Date,Account Code,Description,Debit,Credit,VAT Code,Reference. Put in 3 example rows with placeholders so my bookkeeper sees the format.",
    expect: { csvHeaders: ["Date", "Account Code", "Description", "Debit", "Credit", "VAT Code", "Reference"], csvRows: 3, minPlaceholders: 3, noInventedNumbers: true },
  },
  {
    id: "csv-product-catalogue",
    type: "csv",
    category: "product catalogue",
    variant: "full-data",
    lang: "en",
    brief:
      "Product catalogue as CSV with SKU, name, category, price EUR, stock: TEA-001 Green tea 100g, Tea, 6.90, 140; TEA-002 Earl Grey 100g, Tea, 7.50, 95; MUG-010 Stoneware mug, Kitchen, 14.00, 60; MUG-011 Travel mug, Kitchen, 19.50, 38; GFT-100 Tea gift box, Gifts, 34.00, 22.",
    expect: { csvRows: 5, contains: ["TEA-001", "Earl Grey", "19.5", "GFT-100", "22"], noInventedNumbers: true },
  },
  {
    id: "hu-csv-partners",
    type: "csv",
    category: "partner list",
    variant: "full-data",
    lang: "hu",
    brief:
      "Kérek egy CSV-t a partnereinkről ezekkel az oszlopokkal: név, adószám, város, kapcsolattartó, e-mail. Adatok: Bakony Fa Kft., 12345678-2-19, Veszprém, Horváth Gábor, gabor@example.com; Tisza Pék Bt., 23456789-1-06, Szeged, Molnár Éva, eva@example.com; Zemplén Bor Zrt., 34567890-2-05, Tokaj, Farkas László, laszlo@example.com.",
    expect: { csvHeaders: ["név", "adószám", "város", "kapcsolattartó", "e-mail"], csvRows: 3, contains: ["Bakony Fa", "Molnár Éva", "34567890-2-05", "Tokaj"], noInventedNumbers: true },
  },
];

const FROM_INPUT: Scenario[] = [
  {
    id: "input-sales-summary",
    type: "xlsx",
    category: "sales report",
    variant: "input-file",
    lang: "en",
    input: "sales-q1",
    brief: "Attached is our Q1 sales export. Turn it into an Excel summary: revenue by region and by month, units by product, totals, and one chart of revenue by month split by region.",
    expect: {
      contains: ["North", "South", "Desk lamp", "Floor lamp"],
      charts: 1,
      functions: ["SUM|SUMIFS|SUMIF|SUBTOTAL"],
      results: [
        { label: "Q1 revenue", values: [55_470], tolerance: 1 },
        { label: "North revenue", values: [32_985], tolerance: 1 },
      ],
    },
  },
  {
    id: "input-report-to-deck",
    type: "pptx",
    category: "monthly report",
    variant: "input-file",
    lang: "en",
    input: "ops-report",
    brief: "Turn the attached operations report into a short deck for Monday's management meeting, 5 or 6 slides.",
    expect: { contains: ["184000|184", "170000|170", "96%", "14", "7 minutes|7 min"], maxSlides: 6, noInventedNumbers: true },
  },
];

const EDITS: Scenario[] = [
  {
    id: "edit-update-numbers",
    type: "xlsx",
    category: "budget",
    variant: "edit",
    lang: "en",
    input: "budget-2028",
    brief: "Update the attached budget: Marketing Q3 is now 21,000 and Operations Q4 is 66,500. Keep everything else as it is.",
    expect: {
      contains: ["21000", "66500", "Sales", "Administration"],
      keepsInput: true,
      results: [
        { label: "Marketing year", values: [88_000], tolerance: 0.5 },
        { label: "Operations year", values: [251_500], tolerance: 0.5 },
      ],
    },
  },
  {
    id: "edit-add-section",
    type: "docx",
    category: "HR policy",
    variant: "edit",
    lang: "en",
    input: "handbook",
    brief:
      "Add a section called 'Parental leave' after the holidays section of the attached handbook: staff get 20 weeks of paid leave for the main carer and 4 weeks for the second carer, and must tell HR 8 weeks before. Don't change the other sections.",
    expect: { headings: ["Working hours", "Holidays", "Parental leave", "Sick leave"], contains: ["20 weeks", "4 weeks", "8 weeks", "25 days"], keepsInput: true },
  },
  {
    id: "edit-fix-slide",
    type: "pptx",
    category: "sales pitch",
    variant: "edit",
    lang: "en",
    input: "pitch-deck",
    brief: "Slide 3 of the attached deck has old numbers. The renewal rate should be 94%, not 98%, and the rating is now 4.8. Fix only that slide.",
    expect: { contains: ["94%", "4.8", "65"], absent: ["98%"], minSlides: 5, maxSlides: 5, keepsInput: true },
  },
  {
    id: "edit-fill-template",
    type: "docx",
    category: "form",
    variant: "edit",
    lang: "en",
    input: "supplier-template",
    brief:
      "Fill in the attached supplier form: Birchwood Paper Ltd, 7 Canal Street, Leeds LS1 4AB, VAT GB987654321, contact Hannah Cole, hannah.cole@example.com, payment terms 30 days, start date 1 February 2028.",
    expect: { contains: ["Birchwood Paper", "7 Canal Street", "GB987654321", "Hannah Cole", "hannah.cole@example.com", "30 days", "1 February 2028"], maxPlaceholders: 0, keepsInput: true },
  },
  {
    id: "edit-add-rows",
    type: "xlsx",
    category: "order list",
    variant: "edit",
    lang: "en",
    input: "orders",
    brief: "Add two orders to the attached sheet: SO-1004 Harbour Florist, 25 at 18.00 EUR; SO-1005 Summit Yoga, 10 at 95.00 EUR. The amounts and the total must still be formulas.",
    expect: {
      contains: ["SO-1004", "SO-1005", "Harbour Florist", "Summit Yoga"],
      keepsInput: true,
      formulas: 6,
      results: [
        { label: "SO-1005 amount", values: [950], tolerance: 0.01 },
        { label: "total amount", values: [3_580], tolerance: 0.01 },
      ],
    },
  },
  {
    id: "edit-swap-chart",
    type: "xlsx",
    category: "chart",
    variant: "edit",
    lang: "en",
    input: "web-traffic",
    brief: "The chart in the attached workbook shows visits. Change it to show sign-ups instead, and update the chart title to match.",
    expect: { contains: ["Sign-ups"], charts: 1, keepsInput: true },
  },
  {
    id: "hu-edit-prices",
    type: "xlsx",
    category: "price list",
    variant: "edit",
    lang: "hu",
    input: "hu-prices",
    brief: "A csatolt árlistában az íróasztal nettó ára 72 000 Ft lett, és vegyél fel egy új sort: Fogas, nettó 14 500 Ft, 27% ÁFA. A bruttó ár maradjon képlet.",
    expect: {
      contains: ["72000", "Fogas", "14500"],
      keepsInput: true,
      results: [
        { label: "íróasztal bruttó", values: [91_440], tolerance: 0.5 },
        { label: "fogas bruttó", values: [18_415], tolerance: 0.5 },
      ],
    },
  },
];

export const SCENARIOS: Scenario[] = [...XLSX, ...DOCX, ...PPTX, ...CSV, ...FROM_INPUT, ...EDITS];

/** The 13 briefs of the earlier benchmark, by id. */
export const LEGACY_IDS = [
  "q-cash-plan",
  "q-budget-actual",
  "q-sales-review",
  "q-board-update",
  "q-expense-policy",
  "q-invoice-csv",
  "cash-flow-plan",
  "budget-vs-actual",
  "board-update",
  "quarterly-update",
  "expense-policy",
  "meeting-minutes",
  "invoice-list",
];

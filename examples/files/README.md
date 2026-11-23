# Example files

Real Word, PowerPoint, Excel and CSV files made by the eve-office tools. Click a preview for the brief, the spec and every page; click the file name to download it.

- **From a spec:** hand-written specs in [scripts/example-specs.mjs](../../scripts/example-specs.mjs). `pnpm build && pnpm examples` makes them again; CI checks that the committed files still match their specs.
- **From a model:** a model got a short brief as its only user message and wrote the spec itself through the extension (`pnpm examples --live`, run locally). The specs are the model's (a folder README says when one was changed); `pnpm examples --respec` builds the files from them again with the current engine. The folder README notes any defect.

Previews are LibreOffice renders. Office may show text and charts slightly differently.

## From a spec

| Preview | Type | Title | Made by | Files |
|---|---|---|---|---|
| [<img src="budget-vs-actual/preview-1.png" alt="Budget vs actual, Q3 2026" width="220">](budget-vs-actual/README.md) | xlsx | Budget vs actual, Q3 2026 | spec | [budget-vs-actual.xlsx](budget-vs-actual/budget-vs-actual.xlsx) · [folder](budget-vs-actual) |
| [<img src="cash-flow-plan/preview-1.png" alt="Cash flow plan, H1 2027" width="220">](cash-flow-plan/README.md) | xlsx | Cash flow plan, H1 2027 | spec | [cash-flow-plan.xlsx](cash-flow-plan/cash-flow-plan.xlsx) · [folder](cash-flow-plan) |
| [<img src="board-update/preview-3.png" alt="Board update, November 2026" width="220">](board-update/README.md) | pptx | Board update, November 2026 | spec | [board-update.pptx](board-update/board-update.pptx) · [folder](board-update) |
| [<img src="quarterly-update/preview-3.png" alt="Quarterly update, Q3 2026" width="220">](quarterly-update/README.md) | pptx | Quarterly update, Q3 2026 | spec | [quarterly-update.pptx](quarterly-update/quarterly-update.pptx) · [folder](quarterly-update) |
| [<img src="expense-policy/preview-1.png" alt="Expense policy" width="220">](expense-policy/README.md) | docx | Expense policy | spec | [expense-policy.docx](expense-policy/expense-policy.docx) · [folder](expense-policy) |
| [<img src="meeting-minutes/preview-1.png" alt="Management meeting minutes" width="220">](meeting-minutes/README.md) | docx | Management meeting minutes | spec | [meeting-minutes.docx](meeting-minutes/meeting-minutes.docx) · [folder](meeting-minutes) |
| [<img src="invoice-list/preview-1.png" alt="Open invoices" width="220">](invoice-list/README.md) | csv | Open invoices | spec | [invoice-list.csv](invoice-list/invoice-list.csv) · [folder](invoice-list) |

## From a model

| Preview | Type | Title | Made by | Files |
|---|---|---|---|---|
| [<img src="bakery-cash-plan-claude-sonnet-4-6/preview-1.png" alt="Bakery cash plan" width="220">](bakery-cash-plan-claude-sonnet-4-6/README.md) | xlsx | Bakery cash plan | `anthropic/claude-sonnet-4.6`, 2026-11-22 | [bakery-cash-plan-claude-sonnet-4-6.xlsx](bakery-cash-plan-claude-sonnet-4-6/bakery-cash-plan-claude-sonnet-4-6.xlsx) · [folder](bakery-cash-plan-claude-sonnet-4-6) |
| [<img src="bakery-cash-plan-gpt-5-4-mini/preview-1.png" alt="Bakery cash plan" width="220">](bakery-cash-plan-gpt-5-4-mini/README.md) | xlsx | Bakery cash plan | `openai/gpt-5.4-mini`, 2026-11-22 | [bakery-cash-plan-gpt-5-4-mini.xlsx](bakery-cash-plan-gpt-5-4-mini/bakery-cash-plan-gpt-5-4-mini.xlsx) · [folder](bakery-cash-plan-gpt-5-4-mini) |
| [<img src="bike-shop-q3-deck-claude-sonnet-4-6/preview-2.png" alt="Bike shop Q3 results deck" width="220">](bike-shop-q3-deck-claude-sonnet-4-6/README.md) | pptx | Bike shop Q3 results deck | `anthropic/claude-sonnet-4.6`, 2026-11-22 | [bike-shop-q3-deck-claude-sonnet-4-6.pptx](bike-shop-q3-deck-claude-sonnet-4-6/bike-shop-q3-deck-claude-sonnet-4-6.pptx) · [folder](bike-shop-q3-deck-claude-sonnet-4-6) |
| [<img src="bike-shop-q3-deck-gpt-5-4-mini/preview-2.png" alt="Bike shop Q3 results deck" width="220">](bike-shop-q3-deck-gpt-5-4-mini/README.md) | pptx | Bike shop Q3 results deck | `openai/gpt-5.4-mini`, 2026-11-22 | [bike-shop-q3-deck-gpt-5-4-mini.pptx](bike-shop-q3-deck-gpt-5-4-mini/bike-shop-q3-deck-gpt-5-4-mini.pptx) · [folder](bike-shop-q3-deck-gpt-5-4-mini) |
| [<img src="supplier-payment-policy-claude-sonnet-4-6/preview-1.png" alt="Supplier payment policy" width="220">](supplier-payment-policy-claude-sonnet-4-6/README.md) | docx | Supplier payment policy | `anthropic/claude-sonnet-4.6`, 2026-11-22 | [supplier-payment-policy-claude-sonnet-4-6.docx](supplier-payment-policy-claude-sonnet-4-6/supplier-payment-policy-claude-sonnet-4-6.docx) · [folder](supplier-payment-policy-claude-sonnet-4-6) |
| [<img src="supplier-payment-policy-gpt-5-4-mini/preview-1.png" alt="Supplier payment policy" width="220">](supplier-payment-policy-gpt-5-4-mini/README.md) | docx | Supplier payment policy | `openai/gpt-5.4-mini`, 2026-11-22 | [supplier-payment-policy-gpt-5-4-mini.docx](supplier-payment-policy-gpt-5-4-mini/supplier-payment-policy-gpt-5-4-mini.docx) · [folder](supplier-payment-policy-gpt-5-4-mini) |
| [<img src="open-invoices-claude-sonnet-4-6/preview-1.png" alt="Open invoices" width="220">](open-invoices-claude-sonnet-4-6/README.md) | csv | Open invoices | `anthropic/claude-sonnet-4.6`, 2026-11-22 | [open-invoices-claude-sonnet-4-6.csv](open-invoices-claude-sonnet-4-6/open-invoices-claude-sonnet-4-6.csv) · [folder](open-invoices-claude-sonnet-4-6) |
| [<img src="open-invoices-gpt-5-4-mini/preview-1.png" alt="Open invoices" width="220">](open-invoices-gpt-5-4-mini/README.md) | csv | Open invoices | `openai/gpt-5.4-mini`, 2026-11-22 | [open-invoices-gpt-5-4-mini.csv](open-invoices-gpt-5-4-mini/open-invoices-gpt-5-4-mini.csv) · [folder](open-invoices-gpt-5-4-mini) |

# Quarterly update, Q3 2026

PowerPoint deck: [quarterly-update.pptx](quarterly-update.pptx)

Made from a hand-written spec ([scripts/example-specs.mjs](../../../scripts/example-specs.mjs)) with `office__create_deck`. [spec.json](spec.json) is the tool input. CI re-runs it and checks the committed file still matches.

## Brief

> The owner of a bike shop presents Q3 2026 to the staff: three headline numbers, monthly bike sales against service revenue, what worked and what did not, and the next steps.

## What to look at

- A stat slide with three large numbers and their captions.
- A native column chart that stays editable in PowerPoint.
- A two-column slide and a short bullet slide on the theme colours.

## Tool result

5 slides, 16:9 (title, stat, chart, twoColumn, bullets).

## Known issues

- The short accent bar under each slide title sits on the title's baseline and touches letters that go below it (the "q" in "quarter").
- On the two-column and bullet slides the content fills only the top half of the slide.

## Preview

Rendered with LibreOffice at 100 dpi, every slide. Excel, PowerPoint and Word may lay text out slightly differently.

![Quarterly update, Q3 2026, preview 1](preview-1.png)

![Quarterly update, Q3 2026, preview 2](preview-2.png)

![Quarterly update, Q3 2026, preview 3](preview-3.png)

![Quarterly update, Q3 2026, preview 4](preview-4.png)

![Quarterly update, Q3 2026, preview 5](preview-5.png)

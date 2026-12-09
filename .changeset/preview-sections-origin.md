---
"@vatsonai/office-render": minor
"@vatsonai/office-tools": minor
---

Previews of documents measure each section on its own page size: a wide table in a landscape section no longer reads as too wide, and each new section starts a new page in the page count. A title page that ends with a page break is a cover, not a near-empty page.

Previews of a file another program saved (it names that program; files the create tools make do not) report `origin: "given"`. The result never says to call a create tool again for it, and layout findings no edit can change (column widths, page flow, design choices) come as info. On decks, a line with a few bold labels is measured with only those runs at bold width, so it no longer reads as two lines and overflows its box. Slide number, date and footer boxes are not checked for overflow.

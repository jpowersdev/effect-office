---
"@jpowersdev/effect-office": minor
---

Box layout for PDFs. `Pdf.box` lays blocks out in rows and columns the way CSS flexbox does: `justify`, `align` and `alignSelf`, `gap`, `wrap`, `grow` and `shrink` (no narrower than a word), widths and heights in points or percentages, padding, borders per side (solid, dashed or dotted), rounded corners per corner, and a background. A child box with `position` sits at a set place in its parent, or on the page.

In `flow`, boxes split between pages: a column between its children, a row by cutting each child at the same depth, with the border and padding sliced at the break. `keepTogether` moves a box to the next page instead, and `breakBefore` starts a new page. A box with `fixed` repeats on every page, at the top above the content or at its `position`, for headers and footers; `Pdf.pageNumber()` and `Pdf.pageCount()` show page numbers in any text.

`FlowOptions.columns` and `columnGap` were accepted but ignored; `flow` now lays content out in that many columns. `Pdf.Block` now includes `Box`, so a `switch` over block tags needs a case for it.

---
"@jpowersdev/effect-office": minor
---

Cells in PDF tables can span rows:

- `Pdf.cell` takes `rowSpan`, alone or with `colSpan`, and `valign` to place text at the top, middle or bottom of its cell. As in HTML, later rows leave out the cells that are covered.
- `header` can be a number of rows. Rows that a header cell spans count as headers too, and all of them repeat on each page.
- `Pdf.flow` keeps rows joined by a cell on one page when they fit. When they don't, the table breaks between them and the cell's text carries on.
- Word, HTML, spreadsheet and other files converted to PDF keep their cells over several rows, which used to show in the first row with empty cells below.

A table row taller than a page now continues on the next page. Its text used to run off the bottom.

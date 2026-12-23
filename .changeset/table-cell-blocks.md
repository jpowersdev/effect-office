---
"@jpowersdev/effect-office": minor
---

Table cells can hold paragraphs, lists, images and other tables, not just a line of text:

- Converting between Word, OpenDocument, HTML, EPUB and PDF keeps what is in a cell. A table inside a table cell used to become plain text, and a list lost its bullets.
- `Document.cell`, `Docx.cell`, `Odt.cell` and `Pdf.cell` take a list of blocks. In a PDF, a cell taller than the page carries on to the next.
- `Document.headings`, `links`, `images` and `mapInlines` look inside cells too.
- In Markdown, whose cells are single lines, the blocks of a cell are joined on one line. A table inside a list item or quote now keeps its text as well.

**Breaking:** the cells in `headers` and `rows` of a `Document.Table` are now lists of blocks, as list items already were. A cell with a line of text is one `Paragraph`, and an empty cell is an empty list. Use `Document.blocksText(cell)` where you used `Document.inlinesText(cell)`. Tables made with `Document.table` need no changes.

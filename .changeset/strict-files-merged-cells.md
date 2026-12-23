---
"@jpowersdev/effect-office": minor
---

Word, Excel and PowerPoint files saved as "Strict Open XML" can be opened. They used to be refused. They are written back in the transitional form that Office saves by default.

Merged table cells carry over between formats. `Document.Table` has a new `merged` list, and `Document.cell` creates a cell that spans columns or rows:

- Word, HTML, EPUB and OpenDocument text files are read and written with their merged cells. Slides and sheets are read with theirs.
- An HTML table with `colspan` or `rowspan` no longer has its later cells in the wrong columns.
- A PDF table keeps cells that span columns. One that spans rows is followed by empty cells.
- Columns that no cell starts in, which Word leaves behind wide cells, are left out.
- `Ods.mergedCells` lists the merged ranges of a sheet, as `Xlsx.mergedCells` does.

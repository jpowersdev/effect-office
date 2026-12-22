---
"@jpowersdev/effect-office": minor
---

Xlsx reads formats the way a viewer shows them and sets default formats for whole columns and rows.

- `setColumns` and `setRows` take a `style`, the format of the column's or row's cells that have none of their own. Cells that `setCells` adds there take it.
- `Xlsx.style(sheet, address)` returns the format a cell shows: its own, else its row's or column's, and the top-left cell's inside a merged range. Theme colours (with tint) and indexed colours read as hex RGB.
- `Xlsx.text(sheet, address)` returns a cell's value as Excel shows it, and `Xlsx.formatValue(value, format)` formats any value with an Excel number format: digit placeholders, grouping and scaling, percentages, scientific notation, fractions, sections and conditions, dates and times, elapsed time and text.
- `Xlsx.columnOptions(sheet)` and `Xlsx.rowOptions(sheet)` read widths, heights, hidden flags and default formats back.
- `decode` now also parses the workbook's theme.

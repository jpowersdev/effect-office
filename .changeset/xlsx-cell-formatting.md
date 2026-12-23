---
"@jpowersdev/effect-office": minor
---

Spreadsheet cells can use the rest of Excel's text formatting:

- `Xlsx.setDefaultFont` changes the font of cells that do not set one, `Xlsx.defaultFont` reads it, and `encodeStream` takes a `defaultFont`.
- A cell can hold text with several formats, written with `RichText.text` and read with `Xlsx.richText`.
- Borders take a line style, such as `{ color: "1F3864", style: "double" }`. `Xlsx.style` now returns that form for lines that are not thin, where it used to return only their color.
- Cells can set `indent`, `rotation` and `shrinkToFit`, and `align` and `vAlign` take `"justify"` and `"distributed"`, with `"fill"` for `align`.
- `false` turns off formatting that a cell already has, such as `bold: false`, or `border: { top: false }`.

Setting `align` or `wrapText` no longer centers a cell vertically. Set `vAlign: "center"` to keep that.

Fix the border of a merged range being drawn around its top-left cell only, diagonal borders being lost when another side was set, and a changed font keeping the theme's font.

---
"@jpowersdev/effect-office": minor
---

Text of every script, and text from right to left:

- `Font`, and text in PDFs in a registered font, lay out Arabic, Hebrew, the scripts of India and Southeast Asia and all others as HarfBuzz does, checked against HarfBuzz's own tests. Fonts that use Apple's layout tables are laid out with them.
- Lines that mix directions follow the Unicode bidirectional algorithm. `Font.shape` gives glyphs from left to right as they are seen, and takes a `direction`.
- PDF paragraphs, list items and table cells that start with a Hebrew or Arabic letter run from right to left and start on the right, unless `align` says otherwise. `direction` sets this for a page, a flow, a paragraph, a list, a table, a cell or drawn text, and `rightToLeft` for a box. With `"rtl"`, tables have their first column on the right and bullets go on the right.
- `characterSpacing` goes after letters, no longer after each accent, and joined scripts such as Arabic get none.
- `Pdf.text`, `Pdf.extractText` and `Pdf.textContent` give Hebrew and Arabic in the order they are read, with plain letters in place of presentation forms. They use the `/ActualText` of a file where it has one.
- `Pdf.TextMetrics` lines say their `direction`.

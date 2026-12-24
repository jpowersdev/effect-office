---
"@jpowersdev/effect-office": minor
---

Vertical text, as Chinese, Japanese, Korean and Mongolian are written:

- `Pdf.page` and `Pdf.appendFlow` take a `writingMode`: with `"vertical-rl"` lines run down the page from right to left, and with `"vertical-lr"` from left to right. Paragraphs, lists, tables, boxes and columns all follow. A box with a `writingMode` of its own puts vertical text on an ordinary page, or the other way around, and drawn `text` and `textBox` take one too.
- The `textOrientation` text style stands letters upright or turns them on their side, and `combineUpright` writes a short number across the line in the space of one letter. Left out, letters stand as Unicode says.
- `Font.shape`, `Font.measure`, `Font.breakLines` and `Font.path` take `writingMode` and `textOrientation`, and use the forms and measures a font has for vertical text. Each `Font.Glyph` now has a `yAdvance` and says if it is `sideways`.
- `Pdf.extractText`, `Pdf.text` and `Pdf.textContent` read vertical text line by line, also in files made elsewhere. Before, its letters came out one to a line or mixed up. Vertical lines have an `angle` of -90.

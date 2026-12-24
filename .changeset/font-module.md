---
"@jpowersdev/effect-office": minor
---

A `Font` module reads, measures and writes fonts, and text in PDFs is laid out as browsers do it:

- `Font.decode` reads `.ttf`, `.otf`, `.ttc`, `.woff` and `.woff2` files. `Font.shape` lays out a line with the font's ligatures, kerning, accents and optional features, `Font.measure` and `Font.breakLines` measure and break text, `Font.path` turns text into SVG path data, and `Font.subset` and `Font.encode` write smaller fonts and web fonts.
- `Pdf.registerFont` takes web fonts and font collections, and `Pdf.registerFont`, `Pptx.registerFont` and the `findFont` option of `Pdf.render` take a `Font`.
- Text in a font registered with `Pdf.registerFont` uses the font's ligatures and places accents where the font says, so its widths and line breaks can change a little. The `fontFeatures` text style turns OpenType features on and off, such as `{ liga: false }`.
- Fonts with cubic outlines (`.otf`) are cut down to the glyphs a PDF uses, as TrueType fonts already were.
- Characters that share a glyph, such as a space and a no-break space, stay apart when the text of a PDF is copied or extracted.

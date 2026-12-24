---
"@jpowersdev/effect-office": minor
---

Color fonts and emoji:

- Emoji and other glyphs with colors of their own keep them in PDFs, in page images and as SVG, from every kind of color font: layers and gradients (`COLR`, both versions), pictures (`sbix` and `CBDT`) and SVG drawings. Flags, families, skin tones and other emoji of several characters become one glyph when the font has it. The text can still be searched and copied.
- `Font.svg(font, text, { size })` draws a line of text as SVG elements with its colors.
- Each `Font.Font` now has `hasColors`, and `palettes`, the sets of colors it comes with. `Font.recolor` gives a font with another of them, or with colors of your own.
- Fonts that have only pictures and no outlines can be read. Before, they failed.
- `Font.subset` and `Font.instance` keep the colors.

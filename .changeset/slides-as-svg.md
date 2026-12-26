---
"@jpowersdev/effect-office": minor
---

Slides as SVG:

- `Pptx.svg(deck, slide)` draws a slide as an SVG document: its background, what its master and layout put on it, shapes, text (including preset WordArt warps), pictures (including EMF and WMF vector metafiles), tables, charts (column, bar, line, area, pie, doughnut, scatter, bubble, radar, and combo) and SmartArt, with the theme's colors and fonts. The result lists what could not be drawn in `problems`. Fonts come from `Pptx.registerFont`, or from the `findFont` option, and `fallbackFonts` are for characters that a font does not have.
- `Odp.svg(deck, slide)` and `Odp.registerFont` draw OpenDocument Presentation (`.odp`) slides as SVG documents with the same glyph-outline text engine, embedded pictures, tables, shapes, and master page backgrounds.
- `Font.MissingFont` is what `findFont` is asked for, in `Pdf` as in `Pptx`. `Pdf.MissingFont` is the same type.
- Text that is fitted to its box (`autofit`) is measured as PowerPoint measures it. A line is as tall in every font, shrunk text is rounded to the nearest whole point, and space before the first paragraph does not count. Boxes sized to their text now have the size PowerPoint gives them, so some come out a little larger or smaller than before.
- `Pdf.render` draws the signs of a Symbol font that is not in the file by their codes. Before, they were left out or wrong.

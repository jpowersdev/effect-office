---
"@jpowersdev/effect-office": minor
---

Variable fonts, at any weight, width or slant they have:

- `Font.instance(font, { wght: 650 })` gives a variable font at a place on its axes, as an ordinary font. Outlines, spacing, kerning and features are the ones HarfBuzz gives for that place. The result works everywhere a font does: in PDFs, for fitting text to slides, as SVG paths, and written as a file.
- Each `Font.Font` now has `axes`, which say what can be changed and how far, and `instances`, the styles the font has names for.
- Variable fonts with outlines of the newer kind (`CFF2`) can be read. Before, they failed.

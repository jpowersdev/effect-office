---
"@jpowersdev/effect-office": minor
---

Pptx lays out slide text, tables and images the way PowerPoint does, and changes slide size.

- Paragraphs: `Pptx.paragraph` sets a paragraph's level, alignment, indents, line spacing, space before and after, and its bullet. `Pptx.bullets` and `Pptx.numbered` build nested lists. Bullets can be a character in a font, color and size; numbers can be `1.`, `1)`, `(1)`, `a.`, `A.`, `i.` or `I.` and start anywhere. Text in placeholders keeps the bullets and indents its layout gives each level, and `bullet: false` lines the text up where the bullet was.
- Runs: `Pptx.text` takes character spacing, superscript and subscript, and highlight.
- Text boxes: `padding` on each side, `wrap: false`, `align: "justify"`, and `autofit`: `"shrink"` writes the font scale and line spacing reduction that fit the text, and `"resize"` sizes the box to its text. Both are worked out when the slide is written, since PowerPoint only refits text when it is edited, by measuring the text in its own fonts. Arial, Times New Roman, Courier New, Calibri and Cambria are built in. `Pptx.registerFont` adds any other font from its file, and autofit fails with an error naming a font it has neither for, rather than measure it as another. Placeholders whose layout shrinks text that overflows get the same scale, and ones whose layout resizes the shape get its size; ones in a font that cannot be measured are left for PowerPoint to fit.
- Tables: borders on each side of a cell with width and dash, or none, a table-wide border, row heights, and cell padding and vertical alignment.
- Images: `fit` (`"stretch"`, `"contain"` or `"cover"`) and `crop` on each side, for slide images and placeholder images.
- Slide size: `Pptx.slideSize` reads it and `Pptx.setSlideSize` sets a preset (`"widescreen"`, `"16:9"`, `"16:10"`, `"4:3"`, `"a4"`, `"letter"`) or a custom size, scaling the masters, layouts and slides to fit unless told not to.

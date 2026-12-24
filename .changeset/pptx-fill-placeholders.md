---
"@jpowersdev/effect-office": minor
---

`Pptx` fills the slides that a template already has, and writes slide numbers and dates that PowerPoint keeps up to date:

- `Pptx.fillPlaceholders` puts text, tables, pictures and charts in the placeholders of an existing slide. Text keeps the look of the text it replaces, a picture keeps its frame, and the placeholder keeps its place and animations.
- `Pptx.placeholders` lists the placeholders of a slide with what each one holds.
- `Pptx.slideNumber` and `Pptx.date` can go in any slide text. Slide numbers also follow when slides are added, moved or removed here.
- The built-in layouts have placeholders for the date, a footer and the slide number, so `layoutInfo(Pptx.empty)` lists three more for each layout.
- Slide text with `bold`, `italic`, `underline` or `strike` set to `false` turns off what its layout gives it. It used to be ignored.
- Autofit measures the text of an opened deck in the fonts of its theme. It used to measure it as Arial, whatever the theme's font. A text box with `autofit` in a theme font without built-in widths now needs the font registered with `registerFont`, as for any other font.
- Converting slides keeps slide numbers and dates that are part of a text. They used to be left out.

---
"@jpowersdev/effect-office": minor
---

Several fonts for one text:

- `font` takes a list in PDFs, such as `font: ["Inter", "Noto Sans JP", "Emoji"]`. Each letter comes from the first font that has it, with its marks, and emoji come from the first that has them in color. Standard fonts can be in the list too. Measuring, line breaking, highlights and ellipses follow the same choice.
- `Font.runs(fonts, text)` divides a text among fonts the same way.
- The standard fonts no longer show a `?` for the invisible characters that choose between a plain sign and an emoji.

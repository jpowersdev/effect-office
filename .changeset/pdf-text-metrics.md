---
"@jpowersdev/effect-office": minor
---

Measure and lay out PDF text exactly, with all 14 standard fonts and kerning.

- `Pdf.standardTextMetrics` and `Pdf.textMetrics(doc)` measure text the way the writer lays it out: `width` gives a line's kerned width, `layout` wraps text to a width and returns each line with its width plus the total height, and `font` gives a face's ascent, descent, line gap, cap height and x-height at a size. `textMetrics` also knows the document's registered fonts.
- Widths come from each standard font's Adobe metrics (they were estimated for bold, italic and Courier text), so wrapping and pagination match what is drawn.
- Text is kerned: the writer emits `TJ` with the font's kerning pairs, from the standard fonts' metrics or from a registered font's `GPOS` `kern` feature or legacy `kern` table.
- `font: "symbol"` and `font: "dingbats"` draw in Symbol and ZapfDingbats. Their text has a ToUnicode map so it extracts correctly, and `Pdf.text` decodes these fonts through their built-in encodings.
- Line breaking follows the usual rules: it breaks after spaces, hyphens and dashes (but not before a number), at zero-width spaces and soft hyphens (a soft hyphen shows as "-" only where a line breaks), and between ideographs; it never breaks at no-break spaces; and it splits a word only when the word is too long for the line. Monospaced paragraphs now wrap (they overflowed before).
- `ParagraphOptions["font"]` is typed `StandardFamily | (string & {})`, and drawing ops' text `font` is `StandardFamily`. Line breaks can change in existing documents, because widths are now exact.

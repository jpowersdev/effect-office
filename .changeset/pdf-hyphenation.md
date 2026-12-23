---
"@jpowersdev/effect-office": minor
---

PDF text can be hyphenated. It is off unless you ask for it:

- `Hyphenation.english` divides American English words, and `Hyphenation.fromPatterns` makes a hyphenator for any language that has TeX patterns.
- `Pdf.flow` takes `hyphenate` for all of its paragraphs, lists and tables. Titles and headings stay whole.
- `hyphenate` is also a text style, for one paragraph, cell or span. `false` turns it off.
- The conversions to PDF take `{ hyphenate }`, and `Convert.encodeDocument` takes it as `pdf`.

`textTransform: "capitalize"` no longer puts a capital after a soft hyphen inside a word.

Several examples in the API documentation were wrong and have been corrected.

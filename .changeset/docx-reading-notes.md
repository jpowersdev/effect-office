---
"@jpowersdev/effect-office": minor
---

Reading a Word document no longer loses or repeats parts of it:

- Conversions keep text in content controls, smart tags, simple fields and tracked moves, tables inside table cells, text boxes, underlines, older pictures, and links written as fields. They used to leave these out.
- Text boxes are read once, after the paragraph they are anchored in. `Docx.nodes` and `Docx.header` used to repeat their text in the middle of a line, and moved text was read twice.
- Non-breaking hyphens, symbol font characters and form checkboxes are read as characters.
- `Docx.plainText` reads the text of the whole body, and `Docx.endnotes` lists endnotes.

Footnotes and endnotes carry over between formats. `Document.footnote` puts a note in a document, `Document.footnotes` lists them, and Word, Markdown, HTML, EPUB and OpenDocument text files are read and written with their notes in place. A PDF has them numbered at the end, and OpenDocument headings, lists and tables have them in brackets. `Document.Inline` has the new member `Footnote`, so code that handles every kind of inline content needs a case for it. `Document.plainText` leaves notes out, including Markdown's, which it used to include as paragraphs.

Fix images and links in a Word header, footer or footnote, which were linked to the main document and so did not work.

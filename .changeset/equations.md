---
"@jpowersdev/effect-office": minor
---

Equations are read and written, as TeX. They used to be missing when a Word file was read:

- `Document.math` is an equation in a line of text and `Document.mathBlock` one on its own line. Converting between Word, OpenDocument, HTML, EPUB and Markdown keeps them, and equations on PowerPoint slides are read too.
- `Docx.equation` and `Odt.equation` write equations that can be edited in the program that opens the file. HTML and EPUB have MathML.
- Plain text and PDF have equations on one line, such as `x² + (a + b)/2 ≤ √y`. They are not yet laid out as an equation in a PDF.
- In a Word file, an equation inside a link is written as text. So are equations in the headings, lists and links of an OpenDocument file.
- `\$` in Markdown math no longer ends the equation.

**Breaking:** math in Markdown becomes `Math` and `MathBlock` in a `Document`, where it was `Code` and a `CodeBlock` with the language `math`. `Document.Inline`, `Document.Block`, `Docx.Inline` and `Odt.Inline` have new members, so a `switch` over all of them needs new cases.

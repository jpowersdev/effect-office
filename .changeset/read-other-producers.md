---
"@jpowersdev/effect-office": patch
---

Read files that other libraries and applications wrote, tested against 38 fixtures written by 22 other producers.

- `Pdf.extractText` follows the text and graphics state (CTM, `Tm`/`Td`/`T*`, character, word and
  horizontal spacing, form XObjects) to place glyphs, and joins them into words and lines by
  position and font widths. Before, it dropped spaces between words in most PDFs, letter-spaced others,
  and read nothing from content streams compressed with ASCII85.
- Text decoding supports MacRoman and Standard encodings, `/Differences` glyph names from the Adobe
  Glyph List, ToUnicode ranges that map to several characters, embedded and UCS-2 CMaps, and Type3
  fonts, and expands ligatures such as "ﬁ".
- PDF streams decode ASCIIHex, LZW and RunLength filters and abbreviated filter names, and literal
  strings handle line continuations and bare CR line ends.
- XLSX, DOCX and PPTX parts read whatever namespace prefix the producer bound (the Open XML SDK writes
  `<x:worksheet>`).
- `Xlsx` reads a formula cell with an empty cached value (`<v/>`, as openpyxl writes) as no value.
- ODF text keeps a line break between the paragraphs of a spreadsheet cell or section, and leaves footnote bodies
  out of the paragraph they are anchored in (`Odt.footnotes` reads them).

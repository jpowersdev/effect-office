---
"@jpowersdev/effect-office": minor
---

Editing and reading existing PDFs is more dependable:

- `Pdf.stamp` places a stamp on the page as a viewer shows it. A footer on a rotated or cropped page used to land on its side or outside the page. It also takes a function, to give each page its own stamp, such as a page number.
- `Pdf.pages` gives each page's `width` and `height` as a viewer shows them, after cropping and rotation, as `Pdf.textContent` already did.
- Encoding a page again keeps the crop box and the origin that it inherits from the page tree.
- `Pdf.ReadLimits` limits how much a file may make the reader do. By default, a stream may decode to 256 MiB, and a page may draw 1,000,000 characters, images and forms. Small files made to use up memory or never finish now fail instead.
- Files with a line break after compressed data, a wrong checksum, a wrong stream length or indirect filters are read, where they used to fail or lose text.
- PNG images with a palette, 1, 2, 4 or 16 bits per channel, transparent colors or interlacing can be drawn, and gray and CMYK JPEG images are drawn in their own colors.

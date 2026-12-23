---
"@jpowersdev/effect-office": minor
"@jpowersdev/effect-office-cli": minor
---

PDF pages can be drawn as images, for previews, thumbnails and tools that work on pictures. It is all TypeScript, with nothing native to install:

- `Pdf.render` draws pages as a stream of bitmaps, and `Pdf.renderPage` draws one. Choose the size with `dpi`, or with a `width` and `height` to fit in. The background can be any color or transparent.
- The new `Bitmap` module saves them with `encodePng` and `encodeJpeg`.
- Text, vector drawings, gradients, patterns, transparency and blending, images, annotations and form fields are drawn. `findFont` can supply fonts that a file does not bring along; without it, a similar standard font stands in.
- `problems` on each page lists what could not be drawn. Images stored as CCITT fax, JBIG2 or JPEG 2000 are not supported yet.
- `office render` does the same from the command line.

Reading PDFs is better too:

- Files whose cross-reference table is wrong or missing open, as they do in other readers.
- Names with escapes such as `/My#20Font` are understood, and written correctly.
- Text is found in more files: fonts with custom encodings, indirect widths, symbol fonts, vertical writing, and Windows fonts that are named but not embedded.
- Streams with the TIFF predictor, encrypted strings and streams with bad padding, and encryption settings stored as references can be read.
- Damaged files with absurd sizes, offsets or character widths no longer hang the reader.
- `Pdf.textContent`, `Pdf.images` and `Pdf.annotations` include stamps that have not been encoded yet.

---
"@jpowersdev/effect-office": minor
---

Inspect PDFs: full metadata, images, annotations, signatures, and a typed error for encrypted files.

- `Pdf.Metadata` gains `keywords`, `creator`, `producer`, `creationDate` and `modificationDate` (as `DateTime.Utc`). `decode` reads them from `/Info` and fills in what `/Info` lacks from the document's XMP metadata. `encode` writes them all to `/Info`.
- `Pdf.images(doc, { pages? })` lists the images each page paints, including inline images and images inside form XObjects. For each it gives the box in page coordinates (the same as `textContent`), the pixel size, bits per component, colour space, whether it is a stencil mask, a `format` (`"jpeg"`, `"jpeg2000"`, `"jbig2"`, `"ccitt"` or `"raw"`), the filters, and the bytes as stored, so a JPEG comes out as a JPEG file. Use it with `textContent` to tell scanned pages from born-digital ones. `Pdf.extractImages` is deprecated in its favour: it lists resources rather than painted images, misses inline images and images in forms, and counts pages from 0.
- `Pdf.annotations(doc, { pages? })` lists each page's annotations with their type, box, contents, author and modified date. Links give their `uri`, or the page number they go to (from explicit or named destinations). Widgets give the full name of their form field.
- `Pdf.signatures(doc)` lists signature fields, signed or not, with the signer, date, reason, location, contact info and signature format the signature records, and the page of each field. Signatures are not verified.
- An encrypted PDF that cannot be opened now fails with the new `Encrypted` reason instead of `Unsupported`. `passwordGiven` says whether a password was given. This covers a missing password, a wrong one, and files locked with a certificate rather than a password. Code that matches `OfficeError["reason"]` exhaustively needs a new case.

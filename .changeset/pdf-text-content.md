---
"@jpowersdev/effect-office": minor
---

Read where text sits on a PDF page with `Pdf.textContent`.

Each page's text comes back as runs (text in one font and size along one baseline, split at gaps wide enough to separate table cells) and as lines (the runs that share a baseline, read along it). A run has its box, baseline, font name, size, angle and its glyphs with their boxes.

Coordinates are in points in the page as a viewer shows it: the crop box with the page's rotation applied, origin at the top left. Pages built in the document and not yet encoded are laid out first. `pages` picks the pages to read, and a page the document does not have fails with `NotFound`.

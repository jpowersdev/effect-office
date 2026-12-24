---
"@jpowersdev/effect-office": patch
---

`Pdf.extractText`, `Pdf.text` and `Pdf.textContent` keep the spaces of PDFs printed by Chrome with some fonts, which name a space only in the marked content around it. Before, the words ran together.

---
"@jpowersdev/effect-office": patch
---

Fix two PDF writing bugs. A bullet (`•`) in a standard font was written as an unused character code, which drew right but was lost when the text was read back, by `Pdf.text` among others; it now uses its own code, and reading takes the unused codes as bullets, so files already written read correctly too. A box border on some sides only no longer shows small notches at its ends in some viewers, and a dashed or dotted side between square corners starts its pattern at its own corner.

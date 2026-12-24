---
"@jpowersdev/effect-office": patch
---

A PNG image that says it is larger than its data now fails with a typed `OfficeError` in `Pdf`. Before, one with a very large size could end the program with a `RangeError`.

---
"@jpowersdev/effect-office": minor
---

Charts can style their axes and gridlines: an axis's `gridlines` takes a color, width and dash as well as `true` or `false`, and the new `line` does the same for the axis itself, with `false` hiding the line but not the labels. Both are read back from existing files.

Fix empty text on slides, such as an empty table cell, standing 18 points tall whatever its size, which made its table row too tall.

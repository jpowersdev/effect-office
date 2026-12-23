---
"@jpowersdev/effect-office": minor
---

PDF boxes take `minWidth`, `maxWidth`, `minHeight` and `maxHeight`, applied while a row or column shares out its space, as in CSS. Page margins can differ per side: `margin: { top: 44, right: 48, bottom: 60, left: 48 }` on `Pdf.page` and in `FlowOptions`, with 54 for a side left out. `Page.margin` is therefore a number or an object of sides, which code reading it has to handle.

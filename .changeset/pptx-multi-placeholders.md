---
"@jpowersdev/effect-office": minor
---

Add multi-placeholder PowerPoint template support in `Pptx`:

- Extend `Pptx.LayoutInfo` with structured `slots` (`name`, `type`, `idx`, and resolved `box` in inches with `slideMaster` `a:xfrm` inheritance).
- Add `Slide.placeholders` to populate named, indexed (`idx`), or unique-type layout placeholders with text, `Pptx.placeholderImage` (`contain` / `cover` / `stretch`), or `Pptx.placeholderTable`.
- Add built-in `"Section Header"`, `"Two Content"`, `"Comparison"`, and `"Picture with Caption"` layouts to `Pptx.empty`.

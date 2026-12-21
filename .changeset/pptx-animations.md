---
"@jpowersdev/effect-office": minor
"@jpowersdev/effect-office-cli": minor
---

Add OOXML `<p:timing>` slide animation and click-to-reveal bullet support to `Pptx` and `office`:

- **`Pptx.Slide` (`reveal` & `animations`)**: Add `reveal` presets (`"by-paragraph"`, `"fade-by-paragraph"`, `"fly-in-by-paragraph"`) for one-click bullet reveals across filled non-title text placeholders and text boxes, plus structured `animations` targeting placeholders or freeform `{ shape }` indices with `"appear"` / `"fade"` / `"flyIn"` / `"wipe"` effects, `"click"` / `"withPrevious"` / `"afterPrevious"` triggers (using native PowerPoint `evt="onBegin"` mainSeq triggers and cumulative chain delays), `durationMs`, `delayMs`, `byParagraph`, and `fromParagraph`.
- **`Pptx.animations(deck, slide)`**: Parse slide `<p:timing>` trees back into structured `SlideAnimationInfo` steps.
- **`office patch` & `office inspect`**: Support `reveal` and `animations` in `addSlide` specs (with strict `effect/Schema` validation and ODP rejection) and report per-slide `animations` counts in `office inspect`.

# @jpowersdev/effect-office-cli

## 0.2.1

### Patch Changes

- Updated dependencies [[`aef5fda`](https://github.com/jpowersdev/effect-office/commit/aef5fda430b714df903e5948cbff1887efe68577)]:
  - @jpowersdev/effect-office@0.5.1

## 0.2.0

### Minor Changes

- [#12](https://github.com/jpowersdev/effect-office/pull/12) [`b5d5f23`](https://github.com/jpowersdev/effect-office/commit/b5d5f23ebac8314e158b6c283852a56d30b60a85) Thanks [@jpowersdev](https://github.com/jpowersdev)! - Add OOXML `<p:timing>` slide animation and click-to-reveal bullet support to `Pptx` and `office`:
  
  - **`Pptx.Slide` (`reveal` & `animations`)**: Add `reveal` presets (`"by-paragraph"`, `"fade-by-paragraph"`, `"fly-in-by-paragraph"`) for one-click bullet reveals across filled content text placeholders (excluding titles and chrome placeholders like footers, dates, headers, and slide numbers) and text boxes, plus structured `animations` targeting placeholders or freeform `{ shape }` indices with `"appear"` / `"fade"` / `"flyIn"` / `"wipe"` effects, `"click"` / `"withPrevious"` / `"afterPrevious"` triggers (using native PowerPoint `evt="onBegin"` mainSeq triggers and cumulative chain delays), `durationMs`, `delayMs`, `byParagraph`, and `fromParagraph`.
  - **`Pptx.animations(deck, slide)`**: Parse slide main-sequence `<p:timing>` trees (including `mc:AlternateContent`-wrapped timing) back into structured `SlideAnimationInfo` steps.
  - **`office patch` & `office inspect`**: Support `reveal` and `animations` in `addSlide` specs (with strict `effect/Schema` validation and ODP rejection) and report per-slide `animations` counts in `office inspect`.

### Patch Changes

- Updated dependencies [[`b5d5f23`](https://github.com/jpowersdev/effect-office/commit/b5d5f23ebac8314e158b6c283852a56d30b60a85)]:
  - @jpowersdev/effect-office@0.5.0

## 0.1.0

### Minor Changes

- [#11](https://github.com/jpowersdev/effect-office/pull/11) [`ecbe19b`](https://github.com/jpowersdev/effect-office/commit/ecbe19bf9ce6109a60a5dcc41afee461c21300f0) Thanks [@jpowersdev](https://github.com/jpowersdev)! - Initial release of `@jpowersdev/effect-office-cli` (`office` CLI):
  
  - Add standalone `office` commands: `detect`, `inspect`, `read`, `convert`, `replace`, `patch`, `diff`, `check`, `template`, `run`, and `skill`.
  - Support Schema-validated declarative JSON patches (zero `eval`), local `.potx`/`.dotx`/`.xltx` template registries, and zero-setup `office run <script.ts>` execution with pre-resolved `@jpowersdev/effect-office` and `effect`.
  - Bundle `SKILL.md` for coding agents (`office skill`).

### Patch Changes

- Updated dependencies [[`e248fd6`](https://github.com/jpowersdev/effect-office/commit/e248fd69e918ea42f768ecd9fb8f657a3aaab4a6)]:
  - @jpowersdev/effect-office@0.4.0

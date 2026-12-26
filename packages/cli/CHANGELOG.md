# @jpowersdev/effect-office-cli

## 0.5.0

### Minor Changes

- [#67](https://github.com/jpowersdev/effect-office/pull/67) [`b92f89d`](https://github.com/jpowersdev/effect-office/commit/b92f89dea355789c82f40ca1bb8abd557d0664f1) Thanks [@jpowersdev](https://github.com/jpowersdev)! - Extend `office render` to draw PPTX and ODP slides as `.svg` files (supporting `--pages` selection and numbered output files for multi-slide exports).

### Patch Changes

- Updated dependencies [[`5d22828`](https://github.com/jpowersdev/effect-office/commit/5d22828399973b174991d262ed41128a72aea091), [`453e697`](https://github.com/jpowersdev/effect-office/commit/453e69774b794533596b05cbdaead72bb310164a)]:
  - @jpowersdev/effect-office@0.14.0

## 0.4.2

### Patch Changes

- Updated dependencies [[`ccfd52c`](https://github.com/jpowersdev/effect-office/commit/ccfd52cd5d161501870769cafb79aed97b6fde61), [`41bb7ae`](https://github.com/jpowersdev/effect-office/commit/41bb7aeac2d955d6e631ac40e63a2e086b6553b8), [`ae91c90`](https://github.com/jpowersdev/effect-office/commit/ae91c90c287fdf9088dd759bb1f4a9139d9da0d6), [`9e7d5c5`](https://github.com/jpowersdev/effect-office/commit/9e7d5c539d9f905cc7a55c63dee83091313fd6dc), [`ae91c90`](https://github.com/jpowersdev/effect-office/commit/ae91c90c287fdf9088dd759bb1f4a9139d9da0d6), [`41bb7ae`](https://github.com/jpowersdev/effect-office/commit/41bb7aeac2d955d6e631ac40e63a2e086b6553b8), [`56e1507`](https://github.com/jpowersdev/effect-office/commit/56e15075baf2a58e819bbba5735383bd8faaae26)]:
  - @jpowersdev/effect-office@0.13.0

## 0.4.1

### Patch Changes

- Updated dependencies [[`48deaf5`](https://github.com/jpowersdev/effect-office/commit/48deaf5cdf09543f72237b4c5e55ea45b072dfcf), [`56a0c91`](https://github.com/jpowersdev/effect-office/commit/56a0c9159c82b92d5561b06871872b23f2a48910), [`5af880c`](https://github.com/jpowersdev/effect-office/commit/5af880c2efc4f29895a53b1ca9f658203cf764f6), [`9c8d442`](https://github.com/jpowersdev/effect-office/commit/9c8d44211e9713f8777a2ca94ba119f74c41bc76)]:
  - @jpowersdev/effect-office@0.12.0

## 0.4.0

### Minor Changes

- [#48](https://github.com/jpowersdev/effect-office/pull/48) [`c274af9`](https://github.com/jpowersdev/effect-office/commit/c274af9b88cd76706e0eadb8292e90390379240e) Thanks [@jpowersdev](https://github.com/jpowersdev)! - `office patch` fills the slides that a deck already has with the `fillPlaceholders` operation, and placeholders accept `{ "kind": "slideNumber" }` and `{ "kind": "date" }`. `office inspect` lists the placeholders of each slide with what they hold.

### Patch Changes

- Updated dependencies [[`c274af9`](https://github.com/jpowersdev/effect-office/commit/c274af9b88cd76706e0eadb8292e90390379240e)]:
  - @jpowersdev/effect-office@0.11.0

## 0.3.1

### Patch Changes

- Updated dependencies [[`44a415f`](https://github.com/jpowersdev/effect-office/commit/44a415ff2a7b0e8dc440f45b17f879376204fd32), [`ba78b83`](https://github.com/jpowersdev/effect-office/commit/ba78b83ab44e6d10dd2b8691ac5df2091e6dc92a), [`9cd06d3`](https://github.com/jpowersdev/effect-office/commit/9cd06d3baebeb2dc2d082de8f36f6b6d9de048c9), [`fe8fb24`](https://github.com/jpowersdev/effect-office/commit/fe8fb24ae2417af24207149a7de25e187e376f5b)]:
  - @jpowersdev/effect-office@0.10.0

## 0.3.0

### Minor Changes

- [#39](https://github.com/jpowersdev/effect-office/pull/39) [`aae9da3`](https://github.com/jpowersdev/effect-office/commit/aae9da3f8e3612ff9af9c155eec648dfbe1f7f62) Thanks [@jpowersdev](https://github.com/jpowersdev)! - PDF pages can be drawn as images, for previews, thumbnails and tools that work on pictures. It is all TypeScript, with nothing native to install:
  
  - `Pdf.render` draws pages as a stream of bitmaps, and `Pdf.renderPage` draws one. Choose the size with `dpi`, or with a `width` and `height` to fit in. The background can be any color or transparent.
  - The new `Bitmap` module saves them with `encodePng` and `encodeJpeg`.
  - Text, vector drawings, gradients, patterns, transparency and blending, images, annotations and form fields are drawn, and so are scans stored as CCITT fax, JBIG2 or JPEG 2000. `findFont` can supply fonts that a file does not bring along; without it, a similar standard font stands in.
  - `problems` on each page lists what could not be drawn.
  - `office render` does the same from the command line.
  
  Reading PDFs is better too:
  
  - Files whose cross-reference table is wrong or missing open, as they do in other readers.
  - Names with escapes such as `/My#20Font` are understood, and written correctly.
  - Text is found in more files: fonts with custom encodings, indirect widths, symbol fonts, vertical writing, and Windows fonts that are named but not embedded.
  - Streams with the TIFF predictor, encrypted strings and streams with bad padding, and encryption settings stored as references can be read.
  - Damaged files with absurd sizes, offsets or character widths no longer hang the reader.
  - `Pdf.textContent`, `Pdf.images` and `Pdf.annotations` include stamps that have not been encoded yet.

### Patch Changes

- Updated dependencies [[`aae9da3`](https://github.com/jpowersdev/effect-office/commit/aae9da3f8e3612ff9af9c155eec648dfbe1f7f62)]:
  - @jpowersdev/effect-office@0.9.0

## 0.2.5

### Patch Changes

- Updated dependencies [[`c1353bc`](https://github.com/jpowersdev/effect-office/commit/c1353bc04455ba1455eec66b5dee3d8a545bce37), [`88e7040`](https://github.com/jpowersdev/effect-office/commit/88e704036f396bd710b03381f57b6feb371f0617)]:
  - @jpowersdev/effect-office@0.8.0

## 0.2.4

### Patch Changes

- Updated dependencies [[`6a653aa`](https://github.com/jpowersdev/effect-office/commit/6a653aa15102f99c409d564b65c5b8c56e43785c), [`1c10534`](https://github.com/jpowersdev/effect-office/commit/1c10534b98fb4f9aa3992f59c42e007284a46f64), [`960f433`](https://github.com/jpowersdev/effect-office/commit/960f4338a59fd25c50c52e2e0c992a17152113aa), [`6021756`](https://github.com/jpowersdev/effect-office/commit/6021756e8c8e368f14bcd959a319da3b833c7e33)]:
  - @jpowersdev/effect-office@0.7.0

## 0.2.3

### Patch Changes

- Updated dependencies [[`d83cbe9`](https://github.com/jpowersdev/effect-office/commit/d83cbe9dc62f9bbdf33ea3d26e950dfbfbc7560d)]:
  - @jpowersdev/effect-office@0.6.1

## 0.2.2

### Patch Changes

- Updated dependencies [[`8030fa4`](https://github.com/jpowersdev/effect-office/commit/8030fa4ba850a8b10e681c5b3180b862510fdecb), [`3a6998d`](https://github.com/jpowersdev/effect-office/commit/3a6998d879edbe8a9179e25bc139437b08cac33a), [`028c7af`](https://github.com/jpowersdev/effect-office/commit/028c7afadc12e6277f592ef660c2664d394ab082), [`8bf4a1d`](https://github.com/jpowersdev/effect-office/commit/8bf4a1de3ea25f0f81bf09151fe140aea4c6ef6f), [`7689e17`](https://github.com/jpowersdev/effect-office/commit/7689e1708a7d6284401d2c24d1faecfcdb3b53cb), [`1684d32`](https://github.com/jpowersdev/effect-office/commit/1684d328f0b01edad156474f4633c708f060a12a), [`df84e86`](https://github.com/jpowersdev/effect-office/commit/df84e865b7b0f1adb85ed993581b1d6da31b6f6b), [`b1478b3`](https://github.com/jpowersdev/effect-office/commit/b1478b3d9901c6aaccb708fa4f7b844612632f9a), [`6f48111`](https://github.com/jpowersdev/effect-office/commit/6f481112a5beb98fcc2eba855d533a17780ce5d6), [`09f17b1`](https://github.com/jpowersdev/effect-office/commit/09f17b12fc5b93ff7176fc2aaea55cdb73645271), [`7e28b64`](https://github.com/jpowersdev/effect-office/commit/7e28b64d60e8b2103a8576d95fe23f703cf2a676)]:
  - @jpowersdev/effect-office@0.6.0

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

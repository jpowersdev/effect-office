# Roadmap

Directions for `@jpowersdev/effect-office` and its companion CLI. Unscheduled and subject to change.

## Next

- **Every script in `Font`** — everything HarfBuzz lays out, in pure TypeScript with no dependencies, compared with HarfBuzz at each step. It also has to work in `Pdf` paragraphs, line breaking and copied text. In order:
  1. Right to left: the Unicode bidirectional algorithm, Hebrew, and the joined letters of Arabic, Syriac, N'Ko and the like.
  2. Up and down: vertical text from top to bottom and from bottom to top, with vertical metrics and forms, upright and sideways letters, and Mongolian.
  3. South and Southeast Asia: Indic scripts, Khmer, Myanmar, Thai, Lao, Tibetan and the Universal Shaping Engine for the rest, old Korean, and line breaks for scripts without spaces.
  4. Variable fonts: any weight, width or slant, with the features that depend on them, also embedded in PDFs.
  5. Apple's layout tables (`morx`, `kerx`, `trak`).
  6. Color fonts and emoji: `COLR`, `sbix`, `CBDT` and `SVG` glyphs, and emoji sequences.
- **Slide rendering** — pure-TS `Pptx` and `Odp` to SVG rendering with slide masters, themes, preset shapes, and text drawn with `Font`.
- **UI viewers (`@jpowersdev/effect-office/ui`)** — host-agnostic `effect/ui` viewers and editors for prose, workbooks, slides, email, calendars, and contacts on a tree-shakeable subpath export.

## Longer term

- **Zero-dep HTML + CSS Paged Media to PDF / SVG** — pure-TS HTML5 parser, CSS cascade, Flexbox/Grid/table layout, and `@page` pagination painting directly onto `Pdf` vector primitives and SVG (no headless browser). A first version would cover templates you write yourself: no grid, no SVG output, and a list of the CSS it does not support.
- **Core format depth** — pure-TS spreadsheet formula evaluator, drawing charts without Office (SVG and PDF), PDF write encryption, and additional `Document` formats (`rtf`, `adoc`, `org`, `rst`, `tex`, `typ`, `rss`/`atom`, `opml`, `vtt`/`srt`, `fb2`).

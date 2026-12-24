# Roadmap

Directions for `@jpowersdev/effect-office` and its companion CLI. Unscheduled and subject to change.

## Next

- **The rest of `Font`** — `Font` and `Pdf` lay out horizontal text of every script as HarfBuzz does. Still to come:
  1. Up and down: vertical text in `Font` and `Pdf`, with upright and sideways letters, and Mongolian.
  2. Variable fonts: any weight, width or slant, also embedded in PDFs.
  3. Line breaks for scripts without spaces between words, such as Thai and Khmer.
  4. Color fonts and emoji: `COLR`, `sbix`, `CBDT` and `SVG` glyphs, and emoji sequences.
- **Slide rendering** — pure-TS `Pptx` and `Odp` to SVG rendering with slide masters, themes, preset shapes, and text drawn with `Font`.
- **UI viewers (`@jpowersdev/effect-office/ui`)** — host-agnostic `effect/ui` viewers and editors for prose, workbooks, slides, email, calendars, and contacts on a tree-shakeable subpath export.

## Longer term

- **Zero-dep HTML + CSS Paged Media to PDF / SVG** — pure-TS HTML5 parser, CSS cascade, Flexbox/Grid/table layout, and `@page` pagination painting directly onto `Pdf` vector primitives and SVG (no headless browser). A first version would cover templates you write yourself: no grid, no SVG output, and a list of the CSS it does not support.
- **Core format depth** — pure-TS spreadsheet formula evaluator, drawing charts without Office (SVG and PDF), PDF write encryption, and additional `Document` formats (`rtf`, `adoc`, `org`, `rst`, `tex`, `typ`, `rss`/`atom`, `opml`, `vtt`/`srt`, `fb2`).

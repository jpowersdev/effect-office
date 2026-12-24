# Roadmap

Directions for `@jpowersdev/effect-office` and its companion CLI. Unscheduled and subject to change.

## Next

- **PowerPoint templates, the remaining parts** — new slides already fill every placeholder of a layout. Still to do: filling the placeholders of slides that are already in a deck, and slide numbers and dates that PowerPoint keeps up to date.

## Medium term

- **`Font` module** — a public, zero-dep font engine. Reading and embedding fonts, pair kerning, line breaking and glyph outlines already exist inside `Pdf` and `Pptx`; a public module would share them, and add WOFF and OpenType shaping (`GSUB`/`GPOS`, ligatures).
- **Slide rendering** — pure-TS `Pptx` and `Odp` to SVG rendering with slide masters, themes, preset shapes, and font metrics.
- **UI viewers (`@jpowersdev/effect-office/ui`)** — host-agnostic `effect/ui` viewers and editors for prose, workbooks, slides, email, calendars, and contacts on a tree-shakeable subpath export.

## Longer term

- **Zero-dep HTML + CSS Paged Media to PDF / SVG** — pure-TS HTML5 parser, CSS cascade, Flexbox/Grid/table layout, and `@page` pagination painting directly onto `Pdf` vector primitives and SVG (no headless browser). A first version would cover templates you write yourself: no grid, no SVG output, and a list of the CSS it does not support.
- **Complex script shaping** — UAX #9 BiDi, Arabic/Hebrew contextual joining, Indic/USE syllable shaping, and `COLR`/`CPAL` color emoji across text in PDFs and rendered slides.
- **Core format depth** — pure-TS spreadsheet formula evaluator, drawing charts without Office (SVG and PDF), PDF write encryption, and additional `Document` formats (`rtf`, `adoc`, `org`, `rst`, `tex`, `typ`, `rss`/`atom`, `opml`, `vtt`/`srt`, `fb2`).

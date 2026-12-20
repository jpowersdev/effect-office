# Roadmap

Directions for `@jpowersdev/effect-office` and its companion CLI. Unscheduled and subject to change.

## Next

- **CLI (`@jpowersdev/effect-office-cli`)** — standalone `office` executable and `SKILL.md` for `detect`, `inspect`, `read`, `convert`, `diff`, `check`, `replace`, Schema-validated batch `patch`, template registries (`.potx` / `.dotx` / `.xltx`), and zero-setup `office run <script.ts>`.
- **Multi-placeholder PowerPoint templates** — populate named and indexed slide placeholders (multi-column bodies, subtitles, tables, image slots) in `Pptx` using `Pptx.layoutInfo`.

## Medium term

- **`Font` module** — public zero-dep font engine: TTF/OTF/WOFF parsing, `glyf` + `CFF` subsetting and outline paths, UAX #14 line breaking, and pure-TS OpenType shaping (`GSUB`/`GPOS`, kerning, ligatures).
- **Slide rendering (`Print` / `Render`)** — pure-TS `Pptx` and `Odp` to SVG rendering with slide masters, themes, preset shapes, and font metrics.
- **UI viewers (`@jpowersdev/effect-office/ui`)** — host-agnostic `effect/ui` viewers and editors for prose, workbooks, slides, email, calendars, and contacts on a tree-shakeable subpath export.

## Longer term

- **Zero-dep HTML + CSS Paged Media to PDF / SVG** — pure-TS HTML5 parser, CSS cascade, Flexbox/Grid/table layout, and `@page` pagination painting directly onto `Pdf` vector primitives and SVG (no headless browser).
- **Pure-TS PNG rasterizer** — anti-aliased scanline rasterization of `glyf`/`CFF` glyph curves and vector paths for zero-dep PNG previews.
- **Complex script shaping** — UAX #9 BiDi, Arabic/Hebrew contextual joining, Indic/USE syllable shaping, and `COLR`/`CPAL` color emoji across `Font`, `Pdf`, and `Print`.
- **Core format depth** — pure-TS spreadsheet formula evaluator, pure-TS charts (SVG and DrawingML), PDF write encryption, and additional `Document` formats (`rtf`, `adoc`, `org`, `rst`, `tex`, `typ`, `rss`/`atom`, `opml`, `vtt`/`srt`, `fb2`).

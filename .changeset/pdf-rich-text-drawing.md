---
"@jpowersdev/effect-office": minor
---

Rich text and a full drawing canvas for PDFs.

**Rich text.** Paragraphs, list items, table cells and drawn text take `Pdf.Content`: a string, a `Pdf.span`, or several in a row. A span sets its own font (a standard family or a registered font), bold, italic, size, color, underline, strikethrough, highlight, character spacing, text transform (`uppercase`, `lowercase`, `capitalize`), superscript or subscript, and a link. A `RichText.Text` works as a span. Everything lays out through one engine, so text is measured exactly as it is drawn.

- Paragraphs can be justified (`align: "justify"`) and indent their first line (`indent`). A justified paragraph that `flow` splits across pages stays justified up to its real last line.
- Table cells take the whole text style (`font`, `italic`, `size`, `underline`, and so on) and can be justified.
- `TextMetrics.width` and `layout` measure `Content`; `layout` takes an `indent`, and each line reports its height.
- Converting Markdown, Word, HTML, ODT and EPUB to PDF now keeps bold, italics, underlines, strikethroughs, superscripts, subscripts, inline code and links instead of flattening them to plain text. Links show blue and underlined, and are clickable over just their text.

**Drawing.** `DrawOp` gains `ellipse`, `polygon`, `textBox` (wrapped text in a box, aligned and vertically aligned, with `overflow: "clip"` or `"ellipsis"`), `image` (`fit` `"fill"`, `"contain"` or `"cover"`), `link`, and `group` (transforms applied in order as in SVG, and a clip shape). A `path` takes SVG path data in `d`, every command including arcs, and its segments take quadratic curves. Shapes take gradient fills (linear or radial, any number of stops), `lineCap`, `lineJoin`, `miterLimit`, `fillRule`, `fillOpacity` and `strokeOpacity`. The `text` operation takes `Content`, registered fonts, `align` around its point, and `lineHeight`. A drawing with `origin: "top-left"` measures y down from its top, as SVG and pdfkit do, with text and images still upright. Stamps on existing pages can use all of it, including images, registered fonts, gradients and links.

**Breaking changes.**

- `Paragraph.text`, `TableCell.text`, `List.items` and the `text` drawing operation's `text` are `Content`, not `string`. Code that reads them as strings needs updating.
- Newly rejected: a text size that is not a positive number, SVG path data that can't be read, a path with both `segments` and `d`, and a gradient with no stops.
- A Markdown or HTML paragraph that is a single link used to make its whole box clickable; now the link text is clickable and shows as a link.
- A header table cell with `bold: false` is no longer bold.
- Colors may be written with a leading `#` or as three digits (`"#C00"`).

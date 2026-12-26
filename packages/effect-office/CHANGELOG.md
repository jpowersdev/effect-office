# @jpowersdev/effect-office

## 0.14.0

### Minor Changes

- [#61](https://github.com/jpowersdev/effect-office/pull/61) [`5d22828`](https://github.com/jpowersdev/effect-office/commit/5d22828399973b174991d262ed41128a72aea091) Thanks [@jpowersdev](https://github.com/jpowersdev)! - Slides as SVG:
  
  - `Pptx.svg(deck, slide)` draws a slide as an SVG document: its background, what its master and layout put on it, shapes, text (including preset WordArt warps), pictures (including EMF and WMF vector metafiles), tables, charts (column, bar, line, area, pie, doughnut, scatter, bubble, radar, and combo) and SmartArt, with the theme's colors and fonts. The result lists what could not be drawn in `problems`. Fonts come from `Pptx.registerFont`, or from the `findFont` option, and `fallbackFonts` are for characters that a font does not have.
  - `Odp.svg(deck, slide)` and `Odp.registerFont` draw OpenDocument Presentation (`.odp`) slides as SVG documents with the same glyph-outline text engine, embedded pictures, tables, shapes, and master page backgrounds.
  - `Font.MissingFont` is what `findFont` is asked for, in `Pdf` as in `Pptx`. `Pdf.MissingFont` is the same type.
  - Text that is fitted to its box (`autofit`) is measured as PowerPoint measures it. A line is as tall in every font, shrunk text is rounded to the nearest whole point, and space before the first paragraph does not count. Boxes sized to their text now have the size PowerPoint gives them, so some come out a little larger or smaller than before.
  - `Pdf.render` draws the signs of a Symbol font that is not in the file by their codes. Before, they were left out or wrong.

- [#68](https://github.com/jpowersdev/effect-office/pull/68) [`453e697`](https://github.com/jpowersdev/effect-office/commit/453e69774b794533596b05cbdaead72bb310164a) Thanks [@jpowersdev](https://github.com/jpowersdev)! - Add host-agnostic `effect/ui` viewers on the tree-shakeable `@jpowersdev/effect-office/ui` subpath for all six office archetypes: `WorkbookViewer` (`sheetsFromXlsx`, `sheetsFromOds`), `EmailViewer` (`emailFromEml`, `emailsFromMbox`), `CalendarViewer` (`calendarFromIcal`), and `ContactViewer` (`contactsFromVcard`), alongside `ProseViewer` and `SlideViewer`.

## 0.13.0

### Minor Changes

- [#57](https://github.com/jpowersdev/effect-office/pull/57) [`ccfd52c`](https://github.com/jpowersdev/effect-office/commit/ccfd52cd5d161501870769cafb79aed97b6fde61) Thanks [@jpowersdev](https://github.com/jpowersdev)! - Variable fonts, at any weight, width or slant they have:
  
  - `Font.instance(font, { wght: 650 })` gives a variable font at a place on its axes, as an ordinary font. Outlines, spacing, kerning and features are the ones HarfBuzz gives for that place. The result works everywhere a font does: in PDFs, for fitting text to slides, as SVG paths, and written as a file.
  - Each `Font.Font` now has `axes`, which say what can be changed and how far, and `instances`, the styles the font has names for.
  - Variable fonts with outlines of the newer kind (`CFF2`) can be read. Before, they failed.

- [#55](https://github.com/jpowersdev/effect-office/pull/55) [`41bb7ae`](https://github.com/jpowersdev/effect-office/commit/41bb7aeac2d955d6e631ac40e63a2e086b6553b8) Thanks [@jpowersdev](https://github.com/jpowersdev)! - Vertical text, as Chinese, Japanese, Korean and Mongolian are written:
  
  - `Pdf.page` and `Pdf.appendFlow` take a `writingMode`: with `"vertical-rl"` lines run down the page from right to left, and with `"vertical-lr"` from left to right. Paragraphs, lists, tables, boxes and columns all follow. A box with a `writingMode` of its own puts vertical text on an ordinary page, or the other way around, and drawn `text` and `textBox` take one too.
  - The `textOrientation` text style stands letters upright or turns them on their side, and `combineUpright` writes a short number across the line in the space of one letter. Left out, letters stand as Unicode says.
  - `Font.shape`, `Font.measure`, `Font.breakLines` and `Font.path` take `writingMode` and `textOrientation`, and use the forms and measures a font has for vertical text. Each `Font.Glyph` now has a `yAdvance` and says if it is `sideways`.
  - `Pdf.extractText`, `Pdf.text` and `Pdf.textContent` read vertical text line by line, also in files made elsewhere. Before, its letters came out one to a line or mixed up. Vertical lines have an `angle` of -90.

- [#59](https://github.com/jpowersdev/effect-office/pull/59) [`ae91c90`](https://github.com/jpowersdev/effect-office/commit/ae91c90c287fdf9088dd759bb1f4a9139d9da0d6) Thanks [@jpowersdev](https://github.com/jpowersdev)! - Color fonts and emoji:
  
  - Emoji and other glyphs with colors of their own keep them in PDFs, in page images and as SVG, from every kind of color font: layers and gradients (`COLR`, both versions), pictures (`sbix` and `CBDT`) and SVG drawings. Flags, families, skin tones and other emoji of several characters become one glyph when the font has it. The text can still be searched and copied.
  - `Font.svg(font, text, { size })` draws a line of text as SVG elements with its colors.
  - Each `Font.Font` now has `hasColors`, and `palettes`, the sets of colors it comes with. `Font.recolor` gives a font with another of them, or with colors of your own.
  - Fonts that have only pictures and no outlines can be read. Before, they failed.
  - `Font.subset` and `Font.instance` keep the colors.

- [#60](https://github.com/jpowersdev/effect-office/pull/60) [`9e7d5c5`](https://github.com/jpowersdev/effect-office/commit/9e7d5c539d9f905cc7a55c63dee83091313fd6dc) Thanks [@jpowersdev](https://github.com/jpowersdev)! - Several fonts for one text:
  
  - `font` takes a list in PDFs, such as `font: ["Inter", "Noto Sans JP", "Emoji"]`. Each letter comes from the first font that has it, with its marks, and emoji come from the first that has them in color. Standard fonts can be in the list too. Measuring, line breaking, highlights and ellipses follow the same choice.
  - `Font.runs(fonts, text)` divides a text among fonts the same way.
  - The standard fonts no longer show a `?` for the invisible characters that choose between a plain sign and an emoji.

- [#58](https://github.com/jpowersdev/effect-office/pull/58) [`56e1507`](https://github.com/jpowersdev/effect-office/commit/56e15075baf2a58e819bbba5735383bd8faaae26) Thanks [@jpowersdev](https://github.com/jpowersdev)! - Lines break where Unicode's line breaking rules (UAX [#14](https://github.com/jpowersdev/effect-office/issues/14)) say, in PDFs, in `Font.breakLines` and when text is fitted to slides:
  
  - Thai, Lao, Khmer and Burmese, which have no spaces between words, break between words. The words come from the `Intl.Segmenter` of the runtime. Before, words were cut wherever the line was full.
  - Japanese lines no longer start with a small kana, such as the ゃ of きゃ.
  - Lines can also end after a slash or a question mark inside a word, as in web addresses, and in Tibetan, Balinese, Javanese and other scripts where they do.
  
  Existing documents with such text can get other line breaks.

### Patch Changes

- [#59](https://github.com/jpowersdev/effect-office/pull/59) [`ae91c90`](https://github.com/jpowersdev/effect-office/commit/ae91c90c287fdf9088dd759bb1f4a9139d9da0d6) Thanks [@jpowersdev](https://github.com/jpowersdev)! - A PNG image that says it is larger than its data now fails with a typed `OfficeError` in `Pdf`. Before, one with a very large size could end the program with a `RangeError`.

- [#55](https://github.com/jpowersdev/effect-office/pull/55) [`41bb7ae`](https://github.com/jpowersdev/effect-office/commit/41bb7aeac2d955d6e631ac40e63a2e086b6553b8) Thanks [@jpowersdev](https://github.com/jpowersdev)! - `Pdf.extractText`, `Pdf.text` and `Pdf.textContent` keep the spaces of PDFs printed by Chrome with some fonts, which name a space only in the marked content around it. Before, the words ran together.

## 0.12.0

### Minor Changes

- [#52](https://github.com/jpowersdev/effect-office/pull/52) [`56a0c91`](https://github.com/jpowersdev/effect-office/commit/56a0c9159c82b92d5561b06871872b23f2a48910) Thanks [@jpowersdev](https://github.com/jpowersdev)! - `Font`, and text in PDFs, puts accents on letters by their shapes when a font does not say where they go. Letters of connected scripts join at the height the font gives them (`curs`).

- [#50](https://github.com/jpowersdev/effect-office/pull/50) [`5af880c`](https://github.com/jpowersdev/effect-office/commit/5af880c2efc4f29895a53b1ca9f658203cf764f6) Thanks [@jpowersdev](https://github.com/jpowersdev)! - A `Font` module reads, measures and writes fonts, and text in PDFs is laid out as browsers do it:
  
  - `Font.decode` reads `.ttf`, `.otf`, `.ttc`, `.woff` and `.woff2` files. `Font.shape` lays out a line with the font's ligatures, kerning, accents and optional features, `Font.measure` and `Font.breakLines` measure and break text, `Font.path` turns text into SVG path data, and `Font.subset` and `Font.encode` write smaller fonts and web fonts.
  - `Pdf.registerFont` takes web fonts and font collections, and `Pdf.registerFont`, `Pptx.registerFont` and the `findFont` option of `Pdf.render` take a `Font`.
  - Text in a font registered with `Pdf.registerFont` uses the font's ligatures and places accents where the font says, so its widths and line breaks can change a little. The `fontFeatures` text style turns OpenType features on and off, such as `{ liga: false }`.
  - Fonts with cubic outlines (`.otf`) are cut down to the glyphs a PDF uses, as TrueType fonts already were.
  - Characters that share a glyph, such as a space and a no-break space, stay apart when the text of a PDF is copied or extracted.

- [#53](https://github.com/jpowersdev/effect-office/pull/53) [`9c8d442`](https://github.com/jpowersdev/effect-office/commit/9c8d44211e9713f8777a2ca94ba119f74c41bc76) Thanks [@jpowersdev](https://github.com/jpowersdev)! - Text of every script, and text from right to left:
  
  - `Font`, and text in PDFs in a registered font, lay out Arabic, Hebrew, the scripts of India and Southeast Asia and all others as HarfBuzz does, checked against HarfBuzz's own tests. Fonts that use Apple's layout tables are laid out with them.
  - Lines that mix directions follow the Unicode bidirectional algorithm. `Font.shape` gives glyphs from left to right as they are seen, and takes a `direction`.
  - PDF paragraphs, list items and table cells that start with a Hebrew or Arabic letter run from right to left and start on the right, unless `align` says otherwise. `direction` sets this for a page, a flow, a paragraph, a list, a table, a cell or drawn text, and `rightToLeft` for a box. With `"rtl"`, tables have their first column on the right and bullets go on the right.
  - `characterSpacing` goes after letters, no longer after each accent, and joined scripts such as Arabic get none.
  - `Pdf.text`, `Pdf.extractText` and `Pdf.textContent` give Hebrew and Arabic in the order they are read, with plain letters in place of presentation forms. They use the `/ActualText` of a file where it has one.
  - `Pdf.TextMetrics` lines say their `direction`.

### Patch Changes

- [#54](https://github.com/jpowersdev/effect-office/pull/54) [`48deaf5`](https://github.com/jpowersdev/effect-office/commit/48deaf5cdf09543f72237b4c5e55ea45b072dfcf) Thanks [@jpowersdev](https://github.com/jpowersdev)! - Text in scripts whose fonts have many rules, such as Arabic, Hindi and Urdu, is laid out faster. Which rules start at which glyphs is worked out once for each font instead of tried on every line. A damaged font that asks for more work than is allowed no longer makes text layout crash.

## 0.11.0

### Minor Changes

- [#48](https://github.com/jpowersdev/effect-office/pull/48) [`c274af9`](https://github.com/jpowersdev/effect-office/commit/c274af9b88cd76706e0eadb8292e90390379240e) Thanks [@jpowersdev](https://github.com/jpowersdev)! - `Pptx` fills the slides that a template already has, and writes slide numbers and dates that PowerPoint keeps up to date:
  
  - `Pptx.fillPlaceholders` puts text, tables, pictures and charts in the placeholders of an existing slide. Text keeps the look of the text it replaces, a picture keeps its frame, and the placeholder keeps its place and animations.
  - `Pptx.placeholders` lists the placeholders of a slide with what each one holds.
  - `Pptx.slideNumber` and `Pptx.date` can go in any slide text. Slide numbers also follow when slides are added, moved or removed here.
  - The built-in layouts have placeholders for the date, a footer and the slide number, so `layoutInfo(Pptx.empty)` lists three more for each layout.
  - Slide text with `bold`, `italic`, `underline` or `strike` set to `false` turns off what its layout gives it. It used to be ignored.
  - Autofit measures the text of an opened deck in the fonts of its theme. It used to measure it as Arial, whatever the theme's font. A text box with `autofit` in a theme font without built-in widths now needs the font registered with `registerFont`, as for any other font.
  - Converting slides keeps slide numbers and dates that are part of a text. They used to be left out.

## 0.10.0

### Minor Changes

- [#46](https://github.com/jpowersdev/effect-office/pull/46) [`44a415f`](https://github.com/jpowersdev/effect-office/commit/44a415ff2a7b0e8dc440f45b17f879376204fd32) Thanks [@jpowersdev](https://github.com/jpowersdev)! - Files made to be nested very deeply no longer crash or hang the reader:
  
  - Office, OpenDocument and EPUB files whose XML is nested more than 256 levels fail with an `OfficeError`. The limit was 1024, which overflowed the stack before it was reached.
  - HTML keeps the text of elements nested more than 256 levels, without the nesting. It used to overflow the stack.
  - A line of Markdown with many `-`, `*` or `_` markers is read at once. The time used to double with every marker.

- [#45](https://github.com/jpowersdev/effect-office/pull/45) [`ba78b83`](https://github.com/jpowersdev/effect-office/commit/ba78b83ab44e6d10dd2b8691ac5df2091e6dc92a) Thanks [@jpowersdev](https://github.com/jpowersdev)! - Equations are read and written, as TeX. They used to be missing when a Word file was read:
  
  - `Document.math` is an equation in a line of text and `Document.mathBlock` one on its own line. Converting between Word, OpenDocument, HTML, EPUB and Markdown keeps them, and equations on PowerPoint slides are read too.
  - `Docx.equation` and `Odt.equation` write equations that can be edited in the program that opens the file. HTML and EPUB have MathML.
  - Plain text and PDF have equations on one line, such as `x² + (a + b)/2 ≤ √y`. They are not yet laid out as an equation in a PDF.
  - In a Word file, an equation inside a link is written as text. So are equations in the headings, lists and links of an OpenDocument file.
  - `\$` in Markdown math no longer ends the equation.
  
  **Breaking:** math in Markdown becomes `Math` and `MathBlock` in a `Document`, where it was `Code` and a `CodeBlock` with the language `math`. `Document.Inline`, `Document.Block`, `Docx.Inline` and `Odt.Inline` have new members, so a `switch` over all of them needs new cases.

- [#42](https://github.com/jpowersdev/effect-office/pull/42) [`9cd06d3`](https://github.com/jpowersdev/effect-office/commit/9cd06d3baebeb2dc2d082de8f36f6b6d9de048c9) Thanks [@jpowersdev](https://github.com/jpowersdev)! - Cells in PDF tables can span rows:
  
  - `Pdf.cell` takes `rowSpan`, alone or with `colSpan`, and `valign` to place text at the top, middle or bottom of its cell. As in HTML, later rows leave out the cells that are covered.
  - `header` can be a number of rows. Rows that a header cell spans count as headers too, and all of them repeat on each page.
  - `Pdf.flow` keeps rows joined by a cell on one page when they fit. When they don't, the table breaks between them and the cell's text carries on.
  - Word, HTML, spreadsheet and other files converted to PDF keep their cells over several rows, which used to show in the first row with empty cells below.
  
  A table row taller than a page now continues on the next page. Its text used to run off the bottom.

- [#44](https://github.com/jpowersdev/effect-office/pull/44) [`fe8fb24`](https://github.com/jpowersdev/effect-office/commit/fe8fb24ae2417af24207149a7de25e187e376f5b) Thanks [@jpowersdev](https://github.com/jpowersdev)! - Table cells can hold paragraphs, lists, images and other tables, not just a line of text:
  
  - Converting between Word, OpenDocument, HTML, EPUB and PDF keeps what is in a cell. A table inside a table cell used to become plain text, and a list lost its bullets.
  - `Document.cell`, `Docx.cell`, `Odt.cell` and `Pdf.cell` take a list of blocks. In a PDF, a cell taller than the page carries on to the next.
  - `Document.headings`, `links`, `images` and `mapInlines` look inside cells too.
  - In Markdown, whose cells are single lines, the blocks of a cell are joined on one line. A table inside a list item or quote now keeps its text as well.
  
  **Breaking:** the cells in `headers` and `rows` of a `Document.Table` are now lists of blocks, as list items already were. A cell with a line of text is one `Paragraph`, and an empty cell is an empty list. Use `Document.blocksText(cell)` where you used `Document.inlinesText(cell)`. Tables made with `Document.table` need no changes.

## 0.9.0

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

## 0.8.0

### Minor Changes

- [#38](https://github.com/jpowersdev/effect-office/pull/38) [`c1353bc`](https://github.com/jpowersdev/effect-office/commit/c1353bc04455ba1455eec66b5dee3d8a545bce37) Thanks [@jpowersdev](https://github.com/jpowersdev)! - PDF text can be hyphenated. It is off unless you ask for it:
  
  - `Hyphenation.english` divides American English words, and `Hyphenation.fromPatterns` makes a hyphenator for any language that has TeX patterns.
  - `Pdf.flow` takes `hyphenate` for all of its paragraphs, lists and tables. Titles and headings stay whole.
  - `hyphenate` is also a text style, for one paragraph, cell or span. `false` turns it off.
  - The conversions to PDF take `{ hyphenate }`, and `Convert.encodeDocument` takes it as `pdf`.
  
  `textTransform: "capitalize"` no longer puts a capital after a soft hyphen inside a word.
  
  Several examples in the API documentation were wrong and have been corrected.

- [#36](https://github.com/jpowersdev/effect-office/pull/36) [`88e7040`](https://github.com/jpowersdev/effect-office/commit/88e704036f396bd710b03381f57b6feb371f0617) Thanks [@jpowersdev](https://github.com/jpowersdev)! - Word, Excel and PowerPoint files saved as "Strict Open XML" can be opened. They used to be refused. They are written back in the transitional form that Office saves by default.
  
  Merged table cells carry over between formats. `Document.Table` has a new `merged` list, and `Document.cell` creates a cell that spans columns or rows:
  
  - Word, HTML, EPUB and OpenDocument text files are read and written with their merged cells. Slides and sheets are read with theirs.
  - An HTML table with `colspan` or `rowspan` no longer has its later cells in the wrong columns.
  - A PDF table keeps cells that span columns. One that spans rows is followed by empty cells.
  - Columns that no cell starts in, which Word leaves behind wide cells, are left out.
  - `Ods.mergedCells` lists the merged ranges of a sheet, as `Xlsx.mergedCells` does.

## 0.7.0

### Minor Changes

- [#31](https://github.com/jpowersdev/effect-office/pull/31) [`6a653aa`](https://github.com/jpowersdev/effect-office/commit/6a653aa15102f99c409d564b65c5b8c56e43785c) Thanks [@jpowersdev](https://github.com/jpowersdev)! - Charts can style their axes and gridlines: an axis's `gridlines` takes a color, width and dash as well as `true` or `false`, and the new `line` does the same for the axis itself, with `false` hiding the line but not the labels. Both are read back from existing files.
  
  Fix empty text on slides, such as an empty table cell, standing 18 points tall whatever its size, which made its table row too tall.

- [#35](https://github.com/jpowersdev/effect-office/pull/35) [`1c10534`](https://github.com/jpowersdev/effect-office/commit/1c10534b98fb4f9aa3992f59c42e007284a46f64) Thanks [@jpowersdev](https://github.com/jpowersdev)! - Reading a Word document no longer loses or repeats parts of it:
  
  - Conversions keep text in content controls, smart tags, simple fields and tracked moves, tables inside table cells, text boxes, underlines, older pictures, and links written as fields. They used to leave these out.
  - Text boxes are read once, after the paragraph they are anchored in. `Docx.nodes` and `Docx.header` used to repeat their text in the middle of a line, and moved text was read twice.
  - Non-breaking hyphens, symbol font characters and form checkboxes are read as characters.
  - `Docx.plainText` reads the text of the whole body, and `Docx.endnotes` lists endnotes.
  
  Footnotes and endnotes carry over between formats. `Document.footnote` puts a note in a document, `Document.footnotes` lists them, and Word, Markdown, HTML, EPUB and OpenDocument text files are read and written with their notes in place. A PDF has them numbered at the end, and OpenDocument headings, lists and tables have them in brackets. `Document.Inline` has the new member `Footnote`, so code that handles every kind of inline content needs a case for it. `Document.plainText` leaves notes out, including Markdown's, which it used to include as paragraphs.
  
  Fix images and links in a Word header, footer or footnote, which were linked to the main document and so did not work.

- [#34](https://github.com/jpowersdev/effect-office/pull/34) [`960f433`](https://github.com/jpowersdev/effect-office/commit/960f4338a59fd25c50c52e2e0c992a17152113aa) Thanks [@jpowersdev](https://github.com/jpowersdev)! - Editing and reading existing PDFs is more dependable:
  
  - `Pdf.stamp` places a stamp on the page as a viewer shows it. A footer on a rotated or cropped page used to land on its side or outside the page. It also takes a function, to give each page its own stamp, such as a page number.
  - `Pdf.pages` gives each page's `width` and `height` as a viewer shows them, after cropping and rotation, as `Pdf.textContent` already did.
  - Encoding a page again keeps the crop box and the origin that it inherits from the page tree.
  - `Pdf.ReadLimits` limits how much a file may make the reader do. By default, a stream may decode to 256 MiB, and a page may draw 1,000,000 characters, images and forms. Small files made to use up memory or never finish now fail instead.
  - Files with a line break after compressed data, a wrong checksum, a wrong stream length or indirect filters are read, where they used to fail or lose text.
  - PNG images with a palette, 1, 2, 4 or 16 bits per channel, transparent colors or interlacing can be drawn, and gray and CMYK JPEG images are drawn in their own colors.

- [#33](https://github.com/jpowersdev/effect-office/pull/33) [`6021756`](https://github.com/jpowersdev/effect-office/commit/6021756e8c8e368f14bcd959a319da3b833c7e33) Thanks [@jpowersdev](https://github.com/jpowersdev)! - Spreadsheet cells can use the rest of Excel's text formatting:
  
  - `Xlsx.setDefaultFont` changes the font of cells that do not set one, `Xlsx.defaultFont` reads it, and `encodeStream` takes a `defaultFont`.
  - A cell can hold text with several formats, written with `RichText.text` and read with `Xlsx.richText`.
  - Borders take a line style, such as `{ color: "1F3864", style: "double" }`. `Xlsx.style` now returns that form for lines that are not thin, where it used to return only their color.
  - Cells can set `indent`, `rotation` and `shrinkToFit`, and `align` and `vAlign` take `"justify"` and `"distributed"`, with `"fill"` for `align`.
  - `false` turns off formatting that a cell already has, such as `bold: false`, or `border: { top: false }`.
  
  Setting `align` or `wrapText` no longer centers a cell vertically. Set `vAlign: "center"` to keep that.
  
  Fix the border of a merged range being drawn around its top-left cell only, diagonal borders being lost when another side was set, and a changed font keeping the theme's font.

## 0.6.1

### Patch Changes

- [#29](https://github.com/jpowersdev/effect-office/pull/29) [`d83cbe9`](https://github.com/jpowersdev/effect-office/commit/d83cbe9dc62f9bbdf33ea3d26e950dfbfbc7560d) Thanks [@jpowersdev](https://github.com/jpowersdev)! - Fix two PDF writing bugs. A bullet (`•`) in a standard font was written as an unused character code, which drew right but was lost when the text was read back, by `Pdf.text` among others; it now uses its own code, and reading takes the unused codes as bullets, so files already written read correctly too. A box border on some sides only no longer shows small notches at its ends in some viewers, and a dashed or dotted side between square corners starts its pattern at its own corner.

## 0.6.0

### Minor Changes

- [#26](https://github.com/jpowersdev/effect-office/pull/26) [`8030fa4`](https://github.com/jpowersdev/effect-office/commit/8030fa4ba850a8b10e681c5b3180b862510fdecb) Thanks [@jpowersdev](https://github.com/jpowersdev)! - Charts for slides and worksheets, written and read back through one model.
  
  - New `Chart` module: column, bar, line, area, pie, doughnut and scatter charts, stacked as they are or as percentages, with series drawn as another kind, and series measured on a secondary axis. Charts take titles, legends, data labels, axes (titles, scale, number formats, gridlines, log scale, reversed, rotated labels), colors for each series and point, line widths and dashes, markers, smoothing, and how missing values are drawn. A chart that PowerPoint or Excel would refuse to open, such as a label position the chart does not have, throws an `OfficeError` instead.
  - `Pptx.chart` places a chart on a slide, and `Pptx.placeholderChart` fills a layout's chart or content placeholder. The data is also kept in a workbook inside the presentation, so PowerPoint's Edit Data opens it.
  - `Xlsx.addChart` adds a chart to a worksheet. With `data`, it writes the chart's data into cells and draws the chart from them, but it does not overwrite cells that hold something else. A workbook without a theme gets one, so series take the theme's colors.
  - `Pptx.charts` and `Xlsx.charts` read charts back into the same model, including charts made by other applications. Radar, bubble, stock and surface charts are left out.
  - A slide copied with `Pptx.flatMap` gets its own copy of each chart and its workbook, because two slides cannot share one.
  - `Opc.addPackage` keeps one package inside another, and zips it when the outer package is written. `Opc.copyRelationships` can copy the parts of some relationship types rather than share them.
  
  Breaking: `Pptx.Shape` and `Pptx.PlaceholderContent` now include charts, so code that switches over every case needs a case for them.

- [#27](https://github.com/jpowersdev/effect-office/pull/27) [`028c7af`](https://github.com/jpowersdev/effect-office/commit/028c7afadc12e6277f592ef660c2664d394ab082) Thanks [@jpowersdev](https://github.com/jpowersdev)! - Box layout for PDFs. `Pdf.box` lays blocks out in rows and columns the way CSS flexbox does: `justify`, `align` and `alignSelf`, `gap`, `wrap`, `grow` and `shrink` (no narrower than a word), widths and heights in points or percentages, padding, borders per side (solid, dashed or dotted), rounded corners per corner, and a background. A child box with `position` sits at a set place in its parent, or on the page.
  
  In `flow`, boxes split between pages: a column between its children, a row by cutting each child at the same depth, with the border and padding sliced at the break. `keepTogether` moves a box to the next page instead, and `breakBefore` starts a new page. A box with `fixed` repeats on every page, at the top above the content or at its `position`, for headers and footers; `Pdf.pageNumber()` and `Pdf.pageCount()` show page numbers in any text.
  
  `FlowOptions.columns` and `columnGap` were accepted but ignored; `flow` now lays content out in that many columns. `Pdf.Block` now includes `Box`, so a `switch` over block tags needs a case for it.

- [#28](https://github.com/jpowersdev/effect-office/pull/28) [`8bf4a1d`](https://github.com/jpowersdev/effect-office/commit/8bf4a1de3ea25f0f81bf09151fe140aea4c6ef6f) Thanks [@jpowersdev](https://github.com/jpowersdev)! - PDF boxes take `minWidth`, `maxWidth`, `minHeight` and `maxHeight`, applied while a row or column shares out its space, as in CSS. Page margins can differ per side: `margin: { top: 44, right: 48, bottom: 60, left: 48 }` on `Pdf.page` and in `FlowOptions`, with 54 for a side left out. `Page.margin` is therefore a number or an object of sides, which code reading it has to handle.

- [#21](https://github.com/jpowersdev/effect-office/pull/21) [`7689e17`](https://github.com/jpowersdev/effect-office/commit/7689e1708a7d6284401d2c24d1faecfcdb3b53cb) Thanks [@jpowersdev](https://github.com/jpowersdev)! - Inspect PDFs: full metadata, images, annotations, signatures, and a typed error for encrypted files.
  
  - `Pdf.Metadata` gains `keywords`, `creator`, `producer`, `creationDate` and `modificationDate` (as `DateTime.Utc`). `decode` reads them from `/Info` and fills in what `/Info` lacks from the document's XMP metadata. `encode` writes them all to `/Info`.
  - `Pdf.images(doc, { pages? })` lists the images each page paints, including inline images and images inside form XObjects. For each it gives the box in page coordinates (the same as `textContent`), the pixel size, bits per component, colour space, whether it is a stencil mask, a `format` (`"jpeg"`, `"jpeg2000"`, `"jbig2"`, `"ccitt"` or `"raw"`), the filters, and the bytes as stored, so a JPEG comes out as a JPEG file. Use it with `textContent` to tell scanned pages from born-digital ones. `Pdf.extractImages` is deprecated in its favour: it lists resources rather than painted images, misses inline images and images in forms, and counts pages from 0.
  - `Pdf.annotations(doc, { pages? })` lists each page's annotations with their type, box, contents, author and modified date. Links give their `uri`, or the page number they go to (from explicit or named destinations). Widgets give the full name of their form field.
  - `Pdf.signatures(doc)` lists signature fields, signed or not, with the signer, date, reason, location, contact info and signature format the signature records, and the page of each field. Signatures are not verified.
  - An encrypted PDF that cannot be opened now fails with the new `Encrypted` reason instead of `Unsupported`. `passwordGiven` says whether a password was given. This covers a missing password, a wrong one, and files locked with a certificate rather than a password. Code that matches `OfficeError["reason"]` exhaustively needs a new case.

- [#25](https://github.com/jpowersdev/effect-office/pull/25) [`1684d32`](https://github.com/jpowersdev/effect-office/commit/1684d328f0b01edad156474f4633c708f060a12a) Thanks [@jpowersdev](https://github.com/jpowersdev)! - Rich text and a full drawing canvas for PDFs.
  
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

- [#20](https://github.com/jpowersdev/effect-office/pull/20) [`df84e86`](https://github.com/jpowersdev/effect-office/commit/df84e865b7b0f1adb85ed993581b1d6da31b6f6b) Thanks [@jpowersdev](https://github.com/jpowersdev)! - Read where text sits on a PDF page with `Pdf.textContent`.
  
  Each page's text comes back as runs (text in one font and size along one baseline, split at gaps wide enough to separate table cells) and as lines (the runs that share a baseline, read along it). A run has its box, baseline, font name, size, angle and its glyphs with their boxes.
  
  Coordinates are in points in the page as a viewer shows it: the crop box with the page's rotation applied, origin at the top left. Pages built in the document and not yet encoded are laid out first. `pages` picks the pages to read, and a page the document does not have fails with `NotFound`.

- [#19](https://github.com/jpowersdev/effect-office/pull/19) [`b1478b3`](https://github.com/jpowersdev/effect-office/commit/b1478b3d9901c6aaccb708fa4f7b844612632f9a) Thanks [@jpowersdev](https://github.com/jpowersdev)! - Measure and lay out PDF text exactly, with all 14 standard fonts and kerning.
  
  - `Pdf.standardTextMetrics` and `Pdf.textMetrics(doc)` measure text the way the writer lays it out: `width` gives a line's kerned width, `layout` wraps text to a width and returns each line with its width plus the total height, and `font` gives a face's ascent, descent, line gap, cap height and x-height at a size. `textMetrics` also knows the document's registered fonts.
  - Widths come from each standard font's Adobe metrics (they were estimated for bold, italic and Courier text), so wrapping and pagination match what is drawn.
  - Text is kerned: the writer emits `TJ` with the font's kerning pairs, from the standard fonts' metrics or from a registered font's `GPOS` `kern` feature or legacy `kern` table.
  - `font: "symbol"` and `font: "dingbats"` draw in Symbol and ZapfDingbats. Their text has a ToUnicode map so it extracts correctly, and `Pdf.text` decodes these fonts through their built-in encodings.
  - Line breaking follows the usual rules: it breaks after spaces, hyphens and dashes (but not before a number), at zero-width spaces and soft hyphens (a soft hyphen shows as "-" only where a line breaks), and between ideographs; it never breaks at no-break spaces; and it splits a word only when the word is too long for the line. Monospaced paragraphs now wrap (they overflowed before).
  - `ParagraphOptions["font"]` is typed `StandardFamily | (string & {})`, and drawing ops' text `font` is `StandardFamily`. Line breaks can change in existing documents, because widths are now exact.

- [#16](https://github.com/jpowersdev/effect-office/pull/16) [`6f48111`](https://github.com/jpowersdev/effect-office/commit/6f481112a5beb98fcc2eba855d533a17780ce5d6) Thanks [@jpowersdev](https://github.com/jpowersdev)! - Fix PDF writing and form reading bugs.
  
  - `Pdf.encode` no longer writes `/Producer (effect-office)` into every file; it writes an `/Info` dictionary only for metadata the document sets.
  - Paragraph styles pick the matching standard font for every family: serif bold, italic and bold italic use Times-Bold, Times-Italic and Times-BoldItalic (they rendered as Times-Roman), and bold italic uses Helvetica-BoldOblique or Courier-BoldOblique (the italic was dropped).
  - `Pdf.formFields` reads `/FT /Sig` fields as `type: "signature"`, with `value` telling whether the field is signed. They were read as `"button"`. `FormField["type"]` gains `"signature"`, so an exhaustive match on it needs a new case.
  - `Pdf.fillForm` never writes a value into a signature field.

- [#23](https://github.com/jpowersdev/effect-office/pull/23) [`09f17b1`](https://github.com/jpowersdev/effect-office/commit/09f17b12fc5b93ff7176fc2aaea55cdb73645271) Thanks [@jpowersdev](https://github.com/jpowersdev)! - Pptx lays out slide text, tables and images the way PowerPoint does, and changes slide size.
  
  - Paragraphs: `Pptx.paragraph` sets a paragraph's level, alignment, indents, line spacing, space before and after, and its bullet. `Pptx.bullets` and `Pptx.numbered` build nested lists. Bullets can be a character in a font, color and size; numbers can be `1.`, `1)`, `(1)`, `a.`, `A.`, `i.` or `I.` and start anywhere. Text in placeholders keeps the bullets and indents its layout gives each level, and `bullet: false` lines the text up where the bullet was.
  - Runs: `Pptx.text` takes character spacing, superscript and subscript, and highlight.
  - Text boxes: `padding` on each side, `wrap: false`, `align: "justify"`, and `autofit`: `"shrink"` writes the font scale and line spacing reduction that fit the text, and `"resize"` sizes the box to its text. Both are worked out when the slide is written, since PowerPoint only refits text when it is edited, by measuring the text in its own fonts. Arial, Times New Roman, Courier New, Calibri and Cambria are built in. `Pptx.registerFont` adds any other font from its file, and autofit fails with an error naming a font it has neither for, rather than measure it as another. Placeholders whose layout shrinks text that overflows get the same scale, and ones whose layout resizes the shape get its size; ones in a font that cannot be measured are left for PowerPoint to fit.
  - Tables: borders on each side of a cell with width and dash, or none, a table-wide border, row heights, and cell padding and vertical alignment.
  - Images: `fit` (`"stretch"`, `"contain"` or `"cover"`) and `crop` on each side, for slide images and placeholder images.
  - Slide size: `Pptx.slideSize` reads it and `Pptx.setSlideSize` sets a preset (`"widescreen"`, `"16:9"`, `"16:10"`, `"4:3"`, `"a4"`, `"letter"`) or a custom size, scaling the masters, layouts and slides to fit unless told not to.

- [#22](https://github.com/jpowersdev/effect-office/pull/22) [`7e28b64`](https://github.com/jpowersdev/effect-office/commit/7e28b64d60e8b2103a8576d95fe23f703cf2a676) Thanks [@jpowersdev](https://github.com/jpowersdev)! - Xlsx reads formats the way a viewer shows them and sets default formats for whole columns and rows.
  
  - `setColumns` and `setRows` take a `style`, the format of the column's or row's cells that have none of their own. Cells that `setCells` adds there take it.
  - `Xlsx.style(sheet, address)` returns the format a cell shows: its own, else its row's or column's, and the top-left cell's inside a merged range. Theme colours (with tint) and indexed colours read as hex RGB.
  - `Xlsx.text(sheet, address)` returns a cell's value as Excel shows it, and `Xlsx.formatValue(value, format)` formats any value with an Excel number format: digit placeholders, grouping and scaling, percentages, scientific notation, fractions, sections and conditions, dates and times, elapsed time and text.
  - `Xlsx.columnOptions(sheet)` and `Xlsx.rowOptions(sheet)` read widths, heights, hidden flags and default formats back.
  - `decode` now also parses the workbook's theme.

### Patch Changes

- [#24](https://github.com/jpowersdev/effect-office/pull/24) [`3a6998d`](https://github.com/jpowersdev/effect-office/commit/3a6998d879edbe8a9179e25bc139437b08cac33a) Thanks [@jpowersdev](https://github.com/jpowersdev)! - A font file that is cut short or out of shape now fails as an unsupported `OfficeError` when it is read, where it was a defect.

## 0.5.1

### Patch Changes

- [#14](https://github.com/jpowersdev/effect-office/pull/14) [`aef5fda`](https://github.com/jpowersdev/effect-office/commit/aef5fda430b714df903e5948cbff1887efe68577) Thanks [@jpowersdev](https://github.com/jpowersdev)! - Read files that other libraries and applications wrote, tested against 38 fixtures written by 22 other producers.
  
  - `Pdf.extractText` follows the text and graphics state (CTM, `Tm`/`Td`/`T*`, character, word and
    horizontal spacing, form XObjects) to place glyphs, and joins them into words and lines by
    position and font widths. Before, it dropped spaces between words in most PDFs, letter-spaced others,
    and read nothing from content streams compressed with ASCII85.
  - Text decoding supports MacRoman and Standard encodings, `/Differences` glyph names from the Adobe
    Glyph List, ToUnicode ranges that map to several characters, embedded and UCS-2 CMaps, and Type3
    fonts, and expands ligatures such as "ﬁ".
  - PDF streams decode ASCIIHex, LZW and RunLength filters and abbreviated filter names, and literal
    strings handle line continuations and bare CR line ends.
  - XLSX, DOCX and PPTX parts read whatever namespace prefix the producer bound (the Open XML SDK writes
    `<x:worksheet>`).
  - `Xlsx` reads a formula cell with an empty cached value (`<v/>`, as openpyxl writes) as no value.
  - ODF text keeps a line break between the paragraphs of a spreadsheet cell or section, and leaves footnote bodies
    out of the paragraph they are anchored in (`Odt.footnotes` reads them).

## 0.5.0

### Minor Changes

- [#12](https://github.com/jpowersdev/effect-office/pull/12) [`b5d5f23`](https://github.com/jpowersdev/effect-office/commit/b5d5f23ebac8314e158b6c283852a56d30b60a85) Thanks [@jpowersdev](https://github.com/jpowersdev)! - Add OOXML `<p:timing>` slide animation and click-to-reveal bullet support to `Pptx` and `office`:
  
  - **`Pptx.Slide` (`reveal` & `animations`)**: Add `reveal` presets (`"by-paragraph"`, `"fade-by-paragraph"`, `"fly-in-by-paragraph"`) for one-click bullet reveals across filled content text placeholders (excluding titles and chrome placeholders like footers, dates, headers, and slide numbers) and text boxes, plus structured `animations` targeting placeholders or freeform `{ shape }` indices with `"appear"` / `"fade"` / `"flyIn"` / `"wipe"` effects, `"click"` / `"withPrevious"` / `"afterPrevious"` triggers (using native PowerPoint `evt="onBegin"` mainSeq triggers and cumulative chain delays), `durationMs`, `delayMs`, `byParagraph`, and `fromParagraph`.
  - **`Pptx.animations(deck, slide)`**: Parse slide main-sequence `<p:timing>` trees (including `mc:AlternateContent`-wrapped timing) back into structured `SlideAnimationInfo` steps.
  - **`office patch` & `office inspect`**: Support `reveal` and `animations` in `addSlide` specs (with strict `effect/Schema` validation and ODP rejection) and report per-slide `animations` counts in `office inspect`.

## 0.4.0

### Minor Changes

- [#9](https://github.com/jpowersdev/effect-office/pull/9) [`e248fd6`](https://github.com/jpowersdev/effect-office/commit/e248fd69e918ea42f768ecd9fb8f657a3aaab4a6) Thanks [@jpowersdev](https://github.com/jpowersdev)! - Add multi-placeholder PowerPoint template support in `Pptx`:
  
  - Extend `Pptx.LayoutInfo` with structured `slots` (`name`, `type`, `idx`, and resolved `box` in inches with `slideMaster` `a:xfrm` inheritance).
  - Add `Slide.placeholders` to populate named, indexed (`idx`), or unique-type layout placeholders with text, `Pptx.placeholderImage` (`contain` / `cover` / `stretch`), or `Pptx.placeholderTable`.
  - Add built-in `"Section Header"`, `"Two Content"`, `"Comparison"`, and `"Picture with Caption"` layouts to `Pptx.empty`.

## 0.3.0

### Minor Changes

- [#8](https://github.com/jpowersdev/effect-office/pull/8) [`db8789b`](https://github.com/jpowersdev/effect-office/commit/db8789b81a861a0820faa3e6dc0814ff9faf4a48) Thanks [@jpowersdev](https://github.com/jpowersdev)! - Add public semantic `Document` IR module, expanded `Detect` format/extension/MIME detection, and O(N) `Convert.toDocument`, `Convert.decodeDocument`, `Convert.encodeDocument`, and `Convert.convert` pipelines.

- [#6](https://github.com/jpowersdev/effect-office/pull/6) [`4d82b50`](https://github.com/jpowersdev/effect-office/commit/4d82b50aadf69e45035d8a77caa5f5fe35896c96) Thanks [@jpowersdev](https://github.com/jpowersdev)! - Add Tier 3 essential capabilities and full streaming read/write support across `Pdf`, `Xlsx`, `Ods`, `Vcard`, and `Ical`:
  
  - **PDF AES-256 (V5 / R5–R6) decryption:** Support Standard Security Handler V5 / R5 (SHA-256) and V5 / R6 (ISO 32000-2 Algorithm 2.B) using zero-dependency Web Crypto (`crypto.subtle`), supporting both user and owner passwords, `/Perms` integrity verification, and `/StmF`/`/StrF` crypt filter resolution.
  - **XLSX `<cols>` and shared-formula shifting:** Shift and split `<cols>` column definitions on `Xlsx.insertColumns` / `Xlsx.deleteColumns`, expand shared-formula slave cells (`<f t="shared" si="..."/>`) in `Xlsx.cells` / `Xlsx.cell`, and materialize & shift shared-formula groups accurately on both edited and cross-sheet structural edits.
  - **Streaming XLSX writer & reader (`Xlsx.encodeStream`, `Xlsx.streamRows`, `Xlsx.streamRecords`):** Stream large multi-sheet `.xlsx` workbooks directly into `Stream<Uint8Array, OfficeError | E, R>` via `effect/encoding/Zip`, and stream rows or `Schema`-validated records (with cell-addressed errors) out of `.xlsx` worksheets via `Zip.decode()` + `Xml.elements()` without buffering the worksheet DOM.
  - **Streaming ODS writer & reader (`Ods.encodeStream`, `Ods.streamRows`, `Ods.streamRecords`):** Stream `.ods` archives with uncompressed `mimetype` first and single-pass O(1) streaming row/record reading from either `Uint8Array` or `Stream<Uint8Array>`.
  - **Streaming vCard & iCalendar (`Vcard` & `Ical` `decodeStream`, `encodeStream`, `decodeChannel`, `encodeChannel`):** Incrementally decode and encode arbitrarily large `.vcf` address books and `.ics` calendars across chunk boundaries with O(1) memory per contact or calendar component.

## 0.2.1

### Patch Changes

- [`cb8b35a`](https://github.com/jpowersdev/effect-office/commit/cb8b35afad25ce1cca1979aee6058611ea0d3c1b) Thanks [@jpowersdev](https://github.com/jpowersdev)! - Use standard relative `Target` paths in OPC `.rels` relationship files instead of root-relative leading-slash targets, fixing DOCX/XLSX/PPTX compatibility with macOS Cocoa readers (`textutil`, Preview, QuickLook, Pages, and TextEdit).

## 0.2.0

### Minor Changes

- [#3](https://github.com/jpowersdev/effect-office/pull/3) [`1d7ae2b`](https://github.com/jpowersdev/effect-office/commit/1d7ae2b689afda334ab926bc6c3d7464f1659e92) Thanks [@jpowersdev](https://github.com/jpowersdev)! - Add Tier 2 capabilities across all document, spreadsheet, presentation, PDF, OpenDocument, calendar, contact, email, Markdown, EPUB, conversion, and detection modules, plus automatic `/*#__PURE__*/` tree-shaking annotations via `babel-plugin-annotate-pure-calls` during build:
  
  - **Docx**: page setup, section breaks, different-first-page headers/footers (`firstHeader`/`firstFooter`/`setFirstHeader`/`setFirstFooter`), merged & styled table cells (`colSpan`/`rowSpan`), `tableRows`/`setTableCell`, nested multi-level lists, headings 1–6, fields (`date`/`title`/`author`/`toc`), tab stops, first-line/hanging indents, footnotes, comments, tracked changes (`inserted`/`deleted`/`acceptTrackedChanges`), floating images, and `docProps/core.xml` metadata.
  - **Xlsx**: extended cell styling (`underline`/`strike`/`font`/`vAlign`/`wrapText`), sheet rename/remove, row/column sizing & hiding, merged cells, freeze panes, auto-filters, hyperlinks, comments, data validations, conditional formatting (`cellIs`/`expression`/`colorScale`/`dataBar`), print setup, formula-aware `insertRows`/`deleteRows`/`insertColumns`/`deleteColumns`, embedded images, and core metadata.
  - **Pdf**: vector `drawing` blocks with `/ExtGState` opacity, spanning & styled table cells, clickable link annotations, `/Outlines` bookmarks read/write, `metadata` accessor, page `rotate` & `setCropBox`, lossless `stamp` overlays, AcroForm `formFields` & `fillForm` (with flattening), `extractImages`, and user-password PDF decryption (Standard V1–V4 / R2–R4, RC4-40/128 and AES-128).
  - **Pptx**: speaker notes (`notes`/`setNotes`), preset shape geometry, rotation, opacity, shape hyperlinks, slide transitions, merged & styled table cells, `layoutInfo`, and core metadata.
  - **Odt, Ods, Odp**: shared `meta.xml` metadata, `Odt` headers/footers/links/footnotes/images/nested lists/merged tables, `Ods` OpenFormula cells/styles/merges/column widths/named ranges/rename, and `Odp` shapes/images/tables/speaker notes.
  - **Ical & Vcard**: structured `RRule` parsing/formatting, RFC 5545 `expand` recurrence engine (`DAILY`/`WEEKLY`/`MONTHLY`/`YEARLY`, `BYDAY` ordinals, `BYSETPOS`, IANA `TZID` wall-clock handling, `EXDATE`/`RDATE`, `RECURRENCE-ID` overrides), unified `Ical.append` for `VEVENT`/`VTODO`/`VJOURNAL` plus `VALARM`, `attendeeDetails`/`organizer`/`tzid`, structured vCard `N`/`ADR`/`ORG`/`PHOTO`/`BDAY`/`CATEGORIES`/`GEO`/`SOCIALPROFILE`, and `normalizeVersion`.
  - **Mime, Eml, Mbox**: non-UTF-8 charset decoding (`decodeText`), RFC 2231 `filename*=` & continuations, inline `cid:` `multipart/related` assets, threading (`reply`/`inReplyTo`/`references`), S/MIME inspection (`isSigned`/`isEncrypted`), `mboxo`/`mboxrd`/`mboxcl`/`mboxcl2` modes, and byte-offset `Mbox.index`.
  - **Markdown & Epub**: Markdown footnotes, inline & display math, definition lists, GFM autolinks, reference-style links, HTML entities; EPUB hierarchical TOC (`Chapter.children`) + EPUB 2 `toc.ncx` fallback, `metadata` accessor, cover images, stylesheets, embedded fonts, and full Dublin Core metadata.
  - **Convert & Detect**: dual pipeable `*ToHtml`/`*ToEpub` options, customizable `HtmlTheme` tokens in `HtmlOptions`, `odpToMarkdown`/`odpToHtml`/`odtToPdf`/`epubToPdf`, and byte-level detection for `.rtf`, legacy OLE2 (`.doc`/`.xls`/`.ppt`), and encrypted OOXML packages.

## 0.1.1

### Patch Changes

- [`5a33949`](https://github.com/jpowersdev/effect-office/commit/5a33949164aef3091b5601ae477a4c04d360181c) Thanks [@jpowersdev](https://github.com/jpowersdev)! - Mark package as `"sideEffects": false` to enable bundler tree-shaking across modules.
